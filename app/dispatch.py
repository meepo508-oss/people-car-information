"""เมนู "จัดรถ" (Got 2026-12-24): จับคู่เที่ยวในตารางปั๊ม (ปลายทางอยู่ข้างบน) กับรถที่ยังไม่มีงาน (เบอร์รถอยู่ข้างล่าง)

ข้อมูลเข้า
- ตารางปั๊ม .xlsx : เก็บไฟล์จริงไว้ทั้งไฟล์ ตอนโหลดออกแก้เฉพาะช่อง เบอร์รถ / ลำดับคนขับ / เวลา ของแถวที่ย้าย สูตรทุกช่องคงเดิม
- KM.xlsx (ไฟล์ส่งออกจาก SAP) : ไฟล์ใหญ่เกินที่ Vercel รับ เบราว์เซอร์จึงอ่านเองแล้วส่งมาเฉพาะช่องที่ใช้ (1 Reference = 1 เที่ยวของรถ 1 คัน)
- ชีต "สถานะรถ real-time" แท็บ DATA : พิกัดรถ -> ระยะถนนสายหลักกลับฟลีตศรีราชา (เส้นทางรถบรรทุก) ÷ 40 กม./ชม.

กฎ (Got 2026-12-24 เรียงตามความสำคัญ) กม. = ขาเดียว ของปั๊มที่ไกลสุดในเที่ยว
   สาย: ใกล้ 1-200 / กลาง 201-400 / ไกล 401-600 / ไกลมาก 601+ (ไกลมากใช้กฎเดียวกับไกล + กระจายให้รถปั๊มขับ 2 คนได้ไปทุกคัน)
0. ใส่รถให้ครบทุกเที่ยวก่อน แล้วเตือน เว้นว่างเฉพาะตอนรถไม่พอ (Got 2026-12-26)
1. ขับ 1 คน เลี่ยงสายไกล ถ้ารถขับ 2 คนไม่พอ = ไปเที่ยวไกลที่กม. น้อยสุด ขึ้นแดง (ปั๊มศรีราชาเป็นคันสุดท้าย) ไปสายกลางได้ เลือกเที่ยวที่กม. น้อยสุดก่อน
2. กลับถึงฟลีต + 1 ชม. = ถึงจุดโหลด (Got 2026-12-26) ช้ากว่าเวลาโหลด = เตือนแดง
   งานไกลที่รถขับ 2 คนช้าจนส่งปั๊มไม่ทัน = ให้คันที่พร้อมและถึงปั๊มก่อนไปแทน แม้เป็นปั๊มศรีราชาหรือขับ 1 คน (Got 2026-12-28)
   ดูคู่กับเวลาถึงปั๊มในไฟล์ทุกเที่ยว (Got 2026-12-28): โหลด 2:10 ชม. + ขับถึงปั๊มแรก ถ้าไม่ทัน = เตือน และเลี่ยงคันที่ทำให้ส่งไม่ทัน
   ขับ 1 คน: ขับ 4 ชม. พัก 30 นาที / ขับ 4 พัก 30 / ขับ 2 พัก 10 ชม. วนไป ใช้คิดทั้งเวลากลับและเวลาถึงปั๊ม / ขับ 2 คน ขับต่อเนื่องได้
3. ไม่ให้สายเดิมซ้ำติดกัน (ใกล้-ใกล้ / ไกล-ไกล / ไกลมาก-ไกลมาก) โดยเฉพาะ 3 รอบ / ไกล-ไกลมากต่อกันได้ถ้าไม่มีคันที่เพิ่งไปใกล้-กลาง
   ขับ 1 คน = สลับ ใกล้ - กลาง
   ยกเว้นรถประเภท "ปั๊มศรีราชา" ไปสายใกล้ได้ตลอด แต่ให้สลับระยะสั้น / ยาวในสายใกล้
   และถ้ากม. น้อยกว่ากลุ่มทั้งที่วิ่งต่อเนื่อง (ไม่ใช่น้อยเพราะจอดหายไป) ขยับไปสายกลางบ้าง
   จำเป็นต้องซ้ำจริงๆ: รถที่ถึงเร็วได้งานโหลดเร็ว
   ประวัตินับตามคนด้วย: พขร. ไปขับคันอื่นมา เที่ยวนั้นนับเป็นเที่ยวล่าสุดของเขา
4. เลือกรถที่เวลาตั้งไว้ใกล้เวลาโหลดที่สุด ถ้าต้องเลื่อนเร็วขึ้น เอาคันที่อยู่ใกล้ฟลีตก่อน / คนที่วิ่งน้อยในเดือนนี้ได้สายยาวก่อน / รถที่จอดนาน (ซ่อมหรืออื่นๆ) แล้วกลับมาวิ่ง จัดตามปกติ ไม่เร่งให้สายยาว
   ขับ 2 คน พร้อมแล้ว = ได้งานโหลดเร็ว ไม่จอดรอ (Got 2026-12-28 "ไม่จอดรอ ตายเลยหรอ") สำคัญกว่า ไกล-ไกลมากต่อกัน แต่ไม่ถึงกับให้ซ้ำสายเดิมหรือวิ่งยาว 3 รอบ
   คันที่ถึงเฉียดเวลาโหลด (ไม่ถึง 30 นาที) ก็ให้คันที่จอดพร้อมอยู่ไปก่อน
   (คันที่กลับมาถึงทีหลังได้งานโหลดสายแทน) ยังต้องรอเกิน 13 ชม. = เตือนเหลือง / ขับ 1 คนรอ = ได้พัก ไม่นับ
   ไม่มีพิกัด GPS = ไม่รู้ว่าพร้อมไหม เลือกหลังรถที่รู้ว่าพร้อม และบอกเบอร์รถ (Got 2026-12-28)
5. พขร. ลา/หยุด (Got 2026-12-28 "ต้องไม่เกินวันที่ 30 หรือเกินได้ 1-3 ชม."): งานต้องกลับถึงฟลีตก่อนวันลา เกินได้ไม่เกิน 3 ชม. ไม่มีคันอื่น = ยังใส่รถให้ครบ แล้วเตือนแดง
   คนที่ลาตั้งแต่วันโหลด ไม่นับเป็นคนขับ (รถขับ 2 คนเหลือ 1 คน = ใช้กฎขับ 1 คน)
6. แจ้งเตือนอย่างเดียว ไม่มีผลกับการเลือกรถ: รถไม่พร้อม, บัตร TOP หมด/ใกล้หมด (งานโหลดไทยออยล์), ทำงานติดกันนาน, พขร. เข้างานยังไม่ถึง 4 เดือนในวันโหลด (Got 2026-12-28)

เวลาขับ/พักจริง: แท็บ "บันทึกจอดรถ" ในไฟล์ "สถานะรถ real-time" (apps-script/rest_log.gs จดพิกัดทุก 5 นาที) จอดนิ่งครบ 10 ชม. ที่ไหนก็ได้ = เริ่มรอบใหม่
ยังไม่มีข้อมูล = ประมาณจากเที่ยวล่าสุดใน KM + พิกัดตอนนี้

งานวันก่อนที่ยังไม่จบ (Got 2026-12-27): ชีต "รายงานสถานะรถส่งสถานี" (trips.py) เที่ยวที่ยังไม่มีเวลาออกปั๊มสุดท้าย = รถยังไม่ว่าง
-> เวลากลับถึงฟลีต = ส่งปั๊มที่เหลือครบแล้วกลับ ไม่ใช่ขับกลับจากตรงนี้ทันที / เที่ยวที่ยังไม่มีในไฟล์ KM ใช้จากชีตนี้เช็คสายซ้ำด้วย

รถถึงจุดโหลดจริง (Got 2026-12-26) = ช่องที่เห็นในแอปเท่านั้น ไม่ลงไฟล์ Excel: ถึงแล้วกี่โมง (จากชีตพิกัด) หรือน่าจะถึงกี่โมง

ไฟล์ที่ใส่รถมาแล้ว (Got 2026-12-25 "ถ้าจัดให้แล้วแก้ให้ดูหน่อย แล้วบอกแก้จากเก่าเป็นใหม่")
= ตรวจตามกฎข้างบน แก้เฉพาะเที่ยวที่ผิดกฎโดยสลับรถให้น้อยที่สุด แล้วบอก เดิม -> ใหม่ เพราะอะไร / เที่ยวที่เลยเวลาโหลดแล้วไม่แก้
"""
import base64
import io
import json
import re
import time
import zipfile
from calendar import monthrange
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from math import asin, cos, radians, sin, sqrt
from statistics import median
from urllib.parse import quote
from urllib.request import Request, urlopen

from . import config, db, trips as jobs
from .service import TZ, AppError, master_cfg, now_, read_master, str_
from .sheets import Sheets, SheetsError
from .tms import _fmt, _guard, _load, _pdt, _pump_header, _save, _t, archive_table, parse_when

NEAR_MAX, MID_MAX, FAR_MAX = 200, 400, 600      # กม.: ใกล้ 1-200 / กลาง 201-400 / ไกล 401-600 / ไกลมาก 601+ (Got 2026-12-26)
BAND_TH = {"near": "ใกล้", "mid": "กลาง", "far": "ไกล"}          # กลุ่มที่ใช้กับกฎ: ไกลมากใช้กฎเดียวกับไกล ("เงื่อนไขยังเหมือนเดิม")
KIND_TH = {**BAND_TH, "xfar": "ไกลมาก"}                          # สายที่แสดงให้คนดู
# ไฟล์ KM ที่ส่งออกจาก SAP ตรงๆ ไม่มีช่อง "ต้นทาง" -> ดูจาก Transport Plan Pt (เทียบกับไฟล์ที่ทีมเติมต้นทางเอง 21,945 แถว ธ.ค. 2026)
# 1133 / 1233 (Fleet SR) มีหลายต้นทางปนกัน จึงไม่ใช้เป็นระยะของปั๊ม
ORG_TPP = {"1119": "TOP SR", "1219": "TOP SR", "1113": "คลังNK", "1213": "คลังNK"}
MAX_PUMP = 3 * 1024 * 1024
MAX_KM_ROWS = 60_000
FLEET = (13.117093, 101.015555)         # พิกัดฟลีตศรีราชา (ค่าเดียวกับชีตสถานะรถ)
ROAD_FACTOR = 1.3                       # ระยะตรง -> ระยะถนนโดยประมาณ (ใช้เฉพาะปั๊มที่ไม่มีกม. ในไฟล์ KM)
SPEED = 40                              # กม./ชม. (Got)
VALHALLA = "https://valhalla1.openstreetmap.de/"
OSRM = "https://router.project-osrm.org/table/v1/driving/"
SR_TYPE = "ปั๊มศรีราชา"                    # ประเภทรถในชีตข้อมูลรถ
LOW_KM = 0.95                           # ปั๊มศรีราชา "กม. น้อย" = อยู่ใน 1/4 ล่างของกลุ่ม และต่ำกว่า 95% ของค่ากลาง
RUN_DAYS, RUN_MIN, RUN_GAP = 14, 8, 3   # วิ่งต่อเนื่อง = 14 วันล่าสุดวิ่งอย่างน้อย 8 วัน และไม่หยุดเกิน 3 วันติด

# น้ำหนักของกฎ (มาก = เลี่ยงมาก)
FORBID = 10 ** 9
C_EMPTY, C_LATE, C_FIXED, C_SINGLE_MID, C_ALT_MID, C_TURN_MID = 10 ** 7, 10 ** 6, 3 * 10 ** 6, 10 ** 5, 12000, 4000
C_REPEAT, C_REPEAT3, C_MIDMID, C_EARLY = 2 * 10 ** 4, 5 * 10 ** 4, 4000, 3000
C_LATER_H, C_EARLY_H, C_NOGPS, C_DOUBLE_NEAR, C_UNKNOWN = 400, 800, 3000, 1500, 2000
C_MID_KM, C_SR_VARY, C_AWAY_KM, C_SLOTS = 150, 3000, 15, 1000
C_FAR_KM = 500                          # จำเป็นต้องให้ขับ 1 คนไปไกล: เอาเที่ยวไกลที่ กม. น้อยสุด
C_LONG2, C_LONG3 = 8000, 35000       # ไกล-ไกลมากต่อกัน = สลับสายแล้ว แต่ยังวิ่งยาวติดกัน ใช้เมื่อไม่มีคันที่เพิ่งไปใกล้/กลาง
C_SHARE, SHARE_MAX, SHARE_DAYS = 3000, 5, 30     # ไกลมาก: ต่อเที่ยวที่ได้ไปมากกว่าคันอื่นใน 30 วัน (Got 2026-12-26 "กระจายแบ่งๆ พยายามให้ได้กันทุกคัน")
C_SR_FAR = 2 * 10 ** 7                  # ปั๊มศรีราชาไปไกลเป็นคันสุดท้าย (Got 2026-12-26 "ทำไมรถปั๊มศรีราชา ถึงไปงานไกล")
# แก้รถที่ใส่มาแล้ว: เปลี่ยน 1 เที่ยว / รถที่มีใบงานใน SAP วันนั้นแล้ว (เปลี่ยนแล้วต้องไปแก้ใน SAP ด้วย)
C_CHANGE, C_MOVE, C_HASREF = 5000, 5 * 10 ** 4, 3 * 10 ** 4      # C_MOVE: ตอนแก้เรื่องหนัก เปลี่ยนรถในไฟล์ให้น้อยเที่ยวสุด
C_LATE_H = 15 * 10 ** 4                  # ช้า 4 ชม. = หนักกว่า 1 คันที่โหลดเย็นเมื่อวานแล้วได้งานเร็ว
# โหลดช้าเมื่อวาน = วันนี้ได้งานโหลดช้า (Got 2026-12-27) รอบ 2 / โหลดเย็น = เรื่องหนัก  สายอื่น = เลี่ยง  เวลาเข้าจริงที่ช้ากว่าตั้ง = ดูประกอบ
C_ORDER, C_ORDER_H, C_ORDER2, C_ORDER2_H, C_ACT_H, EVENING = 5 * 10 ** 5, 4 * 10 ** 4, 3 * 10 ** 4, 2000, 1500, 15
C_REST, C_REST_H, C_WAIT = 3 * 10 ** 4, 8000, 20       # ขับ 1 คนพักตามรอบแล้วไปไม่ทันเวลาถึงปั๊ม: ช้าเกิน 1 ชม. ยิ่งช้ายิ่งเลี่ยง (คนพักครบแล้วไปโหลดเร็ว คนที่เพิ่งกลับไปโหลดสาย) / สายซ้ำ: ยิ่งรถรอนานยิ่งเลี่ยง (ชม.² จึงจับคู่ถึงเร็ว-โหลดเร็ว)
# พขร. ลาคาบเที่ยว = เลี่ยงก่อนเรื่องโหลดเย็นเมื่อวาน / เหลือคนขับ 1 คนไปใกล้-กลาง = เลี่ยงถ้าเลือกได้  ไม่มีพิกัด = เลือกหลังคันที่รู้ว่าพร้อม แต่ก่อนคันที่รู้ว่าช้า
C_LEAVE, C_LEAVE_H, C_LEAVE_ONE, C_BLIND, C_SAME = 2 * 10 ** 6, 2 * 10 ** 4, 10 ** 5, 6 * 10 ** 4, 10 ** 4
C_PUMP, C_PUMP_H = 3 * 10 ** 5, 5 * 10 ** 4      # ถึงปั๊มช้ากว่าเวลาในไฟล์ (Got 2026-12-28)
RESCUE_H = 1                            # ชม.: งานไกล คันที่พร้อมต้องถึงปั๊มก่อนคันที่ช้าอย่างน้อยเท่านี้ จึงให้ไปแทน
C_NEAR = 12000                            # เผื่อก่อนโหลดไม่ถึง 30 นาที: มีคันที่จอดพร้อมอยู่ ให้คันนั้นไปก่อน
LEAVE_OK = 3                            # ชม.: งานเกินเข้าไปในวันลาได้ไม่เกินนี้ (Got 2026-12-28)
# รถขับ 2 คนที่พร้อมแล้วต้องได้งานโหลดเร็ว ไม่ใช่จอดรอ (Got 2026-12-28 "ไม่จอดรอ ตายเลยหรอ"): (ชม. ที่รอเกิน PARK_OK)² x C_PARK / เกิน PARK_TAG ชม. = เตือน
C_PARK, PARK_OK, PARK_TAG = 300, 4, 13
# จอดต่างกันไม่เกิน PARK_EVEN ชม. = ถือว่ารอเท่ากัน ให้ดูด้วยว่าใครได้ไกล/ไกลมากน้อยกว่า (Got 2026-12-28 "จอดต่างกัน 2-4 ชม. ให้ดูงานไกล หรือไกลมากด้วย")
# C_TURN: ต่อเที่ยวไกล+ไกลมากที่ได้ไปมากกว่าคันที่น้อยสุดใน 30 วัน / รวมกับ C_SHARE ไม่เกิน TURN_MAX จึงเบากว่าสายซ้ำเสมอ / EVEN_PARK: ช่วงนี้คะแนนจอดรอเหลือเท่านี้ / C_SWAP: ต่อเที่ยวที่เปลี่ยน (สลับ 1 คู่เมื่อได้ไปต่างกันตั้งแต่ 2 เที่ยว)
PARK_EVEN, EVEN_PARK, C_TURN, TURN_MAX, C_SWAP = 4, .25, 1500, 18000, 1000
TIGHT_H, TP_OK = 1, .5                  # ชม.: ขับ 1 คน คนเดิมเพิ่งกลับ เหลือเวลาก่อนโหลดไม่ถึงนี้ = เตือน / เวลาถึงปั๊มในไฟล์เร็วกว่าขับตรงได้ไม่เกินนี้
LATE_OK = 15                            # นาที: เวลาเผื่อเป็นค่าประมาณ ช้าไม่เกินนี้ = เตือนเหลือง ไม่ใช่แดง
PREP = 1                                # ชม.: กลับถึงฟลีต -> ถึงจุดโหลด (Got 2026-12-26 เดิม 2 ชม. ลดเหลือ 1)
DRIVE_STOPS = ((4, .5), (8, .5), (10, 10))   # ขับ 1 คน: ขับครบกี่ ชม. ในรอบ -> พักกี่ ชม. (Got 2026-12-26)
# พักไม่ครบ 10 ชม. แล้วออกรถ = พักเพิ่มเฉพาะที่ขาด (Got 2026-12-28 เลือก "พักแค่ที่ขาด") จอดที่ฟลีตนับทุกครั้ง ที่อื่นนับตั้งแต่ PART_H ชม. (สั้นกว่านั้นอาจเป็นการรอโหลดหรือลงน้ำมัน) หรือจอดจนครบที่ขาด
PART_H, REST_FULL = 4, 10 - 10 / 60     # REST_FULL: บันทึกจอดรถจดทุก 5 นาที จึงเผื่อ 10 นาที เท่ากับ LONG_MIN ใน rest_log.gs
REST_ROWS = 5000                        # อ่านประวัติการจอดท้ายแท็บเท่านี้ (ราว 1 สัปดาห์)
PARKED_DAYS = 6                         # ไม่มีเที่ยวติดกันตั้งแต่กี่วันใน 14 วันล่าสุด = จอดนาน
CARD_NEAR, RUN_WARN = 30, 28            # วัน: บัตรใกล้หมด (เท่าหน้าแดชบอร์ดบัตร) / ทำงานติดกันโดยไม่หยุด (4 สัปดาห์)
NEW_MONTHS = 4                          # พขร. เข้างานยังไม่ถึงกี่เดือน = เตือน (Got 2026-12-28)
NEW_TAG = f"เข้างานไม่ถึง {NEW_MONTHS} เดือน"
# ป้ายเตือนที่แก้ได้ด้วยการเปลี่ยนรถ -> ความหนักของปัญหา (ป้ายอื่น เช่น ไม่มีพิกัด ไม่ใช่เหตุให้เปลี่ยนรถ)
FIXABLE = ((re.compile("^ขับ 1 ไปไกล"), C_EMPTY * 4), (re.compile("^ช่องไม่ตรง"), C_FIXED), (re.compile("^ไม่ทันโหลด"), C_LATE), (re.compile("^พักไม่พอ"), C_REST), (re.compile("^ถึงปั๊มช้า"), C_PUMP), (re.compile(r"^เมื่อวานโหลด .* ได้งานเร็ว$"), C_ORDER), (re.compile("^เมื่อวานโหลด"), C_ORDER2),
           (re.compile(r"^พขร\. .*เหลือขับ 1 คน$"), C_LEAVE_ONE), (re.compile(r"^พขร\. "), C_LEAVE),
           (re.compile(r"ซ้ำ 2 รอบ$"), C_REPEAT), (re.compile(r"ซ้ำ \d+ รอบ$"), C_REPEAT3))
KM_KEEP = 62                            # วัน: จำเที่ยวเก่าจากไฟล์ KM ที่อัพก่อนหน้า (ไฟล์ใหม่บางครั้งมีแค่วันเดียว)
# จุดโหลดของแต่ละต้นทาง: พิกัดกลางของรถที่จอดอยู่จริงในชีตพิกัด 26 ธ.ค. 2026 + ชื่อโรงจ่ายที่ชีตเขียน
LOADS = {"TOP SR": ((13.10993, 100.91335), "ไทยออยล์"), "คลังNK": ((14.36011, 100.87849), "หนองแค"), "คลังLLK": ((13.92421, 100.70233), "ลำลูกกา")}
AT_LOAD_KM, HOME_KM = 2, 3              # กม.: ถือว่าอยู่ที่จุดโหลด / อยู่ที่ฟลีต
WIPE_H = 21                             # น.: ชีตพิกัดล้างเวลาถึง/เข้าโรงจ่ายทุกวัน (resetCycleState)
ARR_BEFORE, ARR_AFTER = 10, 12          # ชม.: เวลาเข้าคลังที่นับเป็นของเที่ยวนี้ (26 ธ.ค. รถเข้าก่อนเวลาในตารางได้ถึง 9:40 ชม. ช้าสุด 5 ชม.)
PUMP_VER = 3                            # รูปแบบที่ parse_pump_open เก็บ


def _n(v):
    try:
        f = float(str_(v).replace(",", "").strip())
        return f if f == f and abs(f) < 1e7 else None
    except ValueError:
        return None


def _vno(v):
    s = re.sub(r"\.0+$", "", _t(v)).strip()
    return str(int(s)) if s.isdigit() else s       # "097" ในชีตพิกัด = 97 ในตารางปั๊ม


def band(km):
    return "" if not km else "near" if km <= NEAR_MAX else "mid" if km <= MID_MAX else "far"


def kind(km):
    return "xfar" if km and km > FAR_MAX else band(km)


# ===================== ชื่อปั๊ม -> กม. =====================
JUNK_RE = re.compile(r"(?:น้ำมัน)?ด่วน(?:มาก|พิเศษ|ที่สุด)?|รอ\s*แก้ไข.*$|รอบ\s*(?:ที่\s*)?\d+|\d+\s*ช่อง|!+")
CO_RE = re.compile(r"บริษัท|บมจ\.?|บจก\.?|หจก\.?|\(?มหาชน\)?|จำกัด")
SLOT_RE = re.compile(r"(\d+)\s*ช่อง")
FLEET_NAMES = {"น้ำมันเข้าฟลีตศรีราชา", "ฟลีตศรีราชา", "เข้าฟลีตศรีราชา", "น้ำมันเข้าฟรีตศรีราชา"}


def name_key(s):
    s = re.sub(r"^(PT[CG])-(STA-)?", "", _t(s).strip(), flags=re.I)
    s = CO_RE.sub("", JUNK_RE.sub("", s))
    s = re.sub(r"\(.*?(\)|$)", "", s)
    return re.sub(r"[\s.\-]", "", s)


def split_dest(raw):
    return [x for x in (p.strip() for p in JUNK_RE.sub("", _t(raw)).split("+")) if x]


def _origin(pick):
    p = _t(pick)
    return "คลังLLK" if "ลำลูกกา" in p or "LLK" in p.upper() else "คลังNK" if "หนองแค" in p else "TOP SR"


def _line_km(p, q):
    a, b, c, d = map(radians, (*p, *q))
    h = sin((c - a) / 2) ** 2 + cos(a) * cos(c) * sin((d - b) / 2) ** 2
    return 2 * 6371 * asin(sqrt(h))


def _road_est(lat, lng):
    return round(_line_km(FLEET, (lat, lng)) * ROAD_FACTOR)


class KmBook:
    """กม. ขาเดียวของแต่ละปั๊มจากต้นทางนั้น (จากเที่ยวจริงในไฟล์ KM) / ไม่มี = ประมาณ แล้วบอกว่าประมาณ"""

    def __init__(self, stations, coords):
        self.km = {}
        self.base = {}
        for org, name, km in stations:
            k = name_key(name)
            if "ขนส่งศรีราชา" in k:
                k = "ฟลีตศรีราชา"
            o = self.km.setdefault(org, {})
            o[k] = min(o.get(k, km), km)
            self.base.setdefault(org, {}).setdefault(re.sub(r"\d+$", "", k), []).append(km)
        self.coords = {}
        for name, lat, lng in coords:
            self.coords.setdefault(name_key(name), (lat, lng))

    def find(self, org, name):
        """-> (km, "" | วิธีประมาณ)"""
        k = name_key(name)
        if k in FLEET_NAMES:
            k = "ฟลีตศรีราชา"
        o = self.km.get(org, {})
        for x in (k, k + "1", re.sub(r"(?<=\D)1$", "", k)):
            if x in o:
                return o[x], ""
        for x in (k, k + "1"):
            if x in self.coords and org == "TOP SR":
                return _road_est(*self.coords[x]), "ประมาณจากพิกัดปั๊ม"
        b = self.base.get(org, {}).get(re.sub(r"\d+$", "", k))
        if b:
            return round(sum(b) / len(b)), "ใช้ค่าเฉลี่ยของปั๊มชื่อเดียวกัน"
        return (19, "ประมาณ") if k == "ฟลีตศรีราชา" else (None, "")


# ===================== อัพไฟล์ KM (แถวย่อจากเบราว์เซอร์) =====================
def crew_names(v):
    """Driver name ใน SAP "นายก ข/นายค ง" -> ["ก ข", "ค ง"]"""
    return [x for x in (re.sub(r"\s+", " ", re.sub(r"^\s*(?:นางสาว|น\.ส\.|นาย|นาง)\s*", "", x)).strip() for x in str_(v).split("/")) if x]


def pkey(name):
    return "".join(re.sub(r"\s", "", x) for x in crew_names(name)[:1])


def parse_km(rows):
    """แถวย่อ [ref, เบอร์รถ, วันที่ yyyy-mm-dd, เวลาเริ่มโหลด, Distance, กิโลวิ่ง, Ship to Name, ต้นทาง, ชื่อ พขร.]
    -> {trips: [[เบอร์รถ, วัน, เวลา, กม.ขาเดียว, ปลายทางสุดท้าย, ref, [ชื่อ พขร.]]], stations: [[ต้นทาง, ชื่อ, กม.]]}"""
    refs, st, bad = {}, {}, 0
    for r in rows:
        if not isinstance(r, (list, tuple)) or len(r) < 8:
            bad += 1
            continue
        ref, vno, day, tm, dist, run, ship, org = (str_(x).strip() for x in r[:8])
        vno, km = _vno(vno), _n(dist)
        org = ORG_TPP.get(org, "อื่น " + org) if org.isdigit() or not org else org
        if not ref or not vno or not re.fullmatch(r"\d{4}-\d\d-\d\d", day):
            bad += 1
            continue
        e = refs.setdefault((ref, vno), {"d": day, "t": tm[:5], "km": 0, "run": 0, "to": "", "far": -1, "who": []})
        e["who"] = e["who"] or crew_names(r[8] if len(r) > 8 else "")
        if (day, tm[:5]) < (e["d"], e["t"]) and tm:
            e["d"], e["t"] = day, tm[:5]
        e["run"] = max(e["run"], _n(run) or 0)
        if km and km > 0:
            e["km"] = max(e["km"], km)
            if km > e["far"]:
                e["far"], e["to"] = km, re.sub(r"^PT[CG]-(STA-)?", "", ship)[:40]
            if ship:
                k = (org, ship)
                st[k] = min(st.get(k, km), km)
    trips = [[v, e["d"], e["t"], round(e["run"] / 2) if e["run"] else round(e["km"]), e["to"], ref, e["who"]]
             for (ref, v), e in refs.items()]
    trips.sort(key=lambda x: (x[0], x[1], x[2], x[5]))
    return {"trips": trips, "stations": [[o, n, round(k)] for (o, n), k in sorted(st.items())]}, bad


TAB_PUMP, TAB_KM = "จัดรถ : ตารางปั๊ม", "จัดรถ : KM"      # แท็บในชีต TMS (Got 2026-12-24 "เอาข้อมูลไปฝากไว้ ชีต TMS ถ้าอัพใหม่ก็ลบของเก่า")
KM_HEAD = ["Reference", "เบอร์รถ", "วันที่", "เวลา", "กม. ขาเดียว (Distance)", "กิโลวิ่ง", "ปลายทาง", "ต้นทาง / Plan Pt"]


def _km_row(r):
    r = [str_(x) for x in (list(r) + [""] * 8)[:8]]
    d = r[2].split("-")
    num = lambda x: x if _n(x) is None else _n(x)  # noqa: E731
    return [r[0], _vno(r[1]), "/".join(reversed(d)) if len(d) == 3 else r[2], r[3], num(r[4]), num(r[5]), r[6], r[7]]


def merge_km(old, new):
    """ไฟล์ KM ใหม่แทนข้อมูลของวันที่มีในไฟล์นั้น / วันอื่นใช้ของเดิมต่อ (ไม่งั้นไฟล์ที่มีแค่วันเดียวทำให้เช็คสายซ้ำไม่ได้)"""
    if not old:
        return new
    days, refs = {t[1] for t in new["trips"]}, {t[5] for t in new["trips"]}
    top = max(days | {t[1] for t in old["trips"]})
    first = (datetime.strptime(top, "%Y-%m-%d") - timedelta(days=KM_KEEP)).strftime("%Y-%m-%d")
    trips = [t for t in old["trips"] if t[1] >= first and t[1] not in days and t[5] not in refs] + new["trips"]
    trips.sort(key=lambda x: (x[0], x[1], x[2], x[5]))
    st = {}
    for o, n, k in old["stations"] + new["stations"]:
        st[(o, n)] = min(st.get((o, n), k), k)
    return {"trips": trips, "stations": [[o, n, k] for (o, n), k in sorted(st.items())]}


def upload_km(user, name, rows, names=None, sh=None):
    """names = รายชื่อปลายทางไม่ซ้ำ (แถวส่งมาเป็นลำดับในรายชื่อนี้ ให้ข้อมูลเล็กลง)"""
    _guard(user)
    if isinstance(names, list) and isinstance(rows, list):
        nm = lambda i: names[i] if isinstance(i, int) and 0 <= i < len(names) else i  # noqa: E731
        rows = [[*r[:6], nm(r[6]), r[7], *map(nm, r[8:9])] if isinstance(r, list) and len(r) > 7 else r for r in rows]
    if not isinstance(rows, list) or not rows:
        raise AppError('ไม่พบข้อมูลในไฟล์ KM (ต้องมีแท็บที่มีหัว Reference / เบอร์รถ / Distance / Scheduling end)')
    if len(rows) > MAX_KM_ROWS:
        raise AppError("ไฟล์ KM มีแถวมากเกินไป ให้ตัดเหลือ 1-2 เดือนล่าสุด")
    data, bad = parse_km(rows)
    if not data["trips"]:
        raise AppError("อ่านไฟล์ KM แล้วไม่มีเที่ยวที่ใช้ได้เลย (Reference / เบอร์รถ / วันที่ ว่าง)")
    days = [t[1] for t in data["trips"]]
    f0, f1, n = min(days), max(days), len(data["trips"])
    data = merge_km(_load("dsp_km")[0], data)
    days = [t[1] for t in data["trips"]]
    info = {"name": str_(name)[:120], "trips": len(data["trips"]), "vehicles": len({t[0] for t in data["trips"]}),
            "from": min(days), "to": max(days), "bad": bad, "nokm": sum(1 for t in data["trips"] if not t[3]),
            "file": {"from": f0, "to": f1, "trips": n}}
    _save("dsp_km", data, info, user)
    ar = archive_table(user, TAB_KM, [KM_HEAD] + [_km_row(r) for r in rows if isinstance(r, list)], "ไฟล์ KM (จัดรถ)", info["name"],
                       n, f"{f0} ถึง {f1}", "", sh)
    return {**state(user), "archive": ar}


# ===================== อัพตารางปั๊ม =====================
def _ndrivers(*names):
    return sum(1 for x in names if _t(x) not in ("", "0", "0.0"))


def _k12(v):
    """ช่อง พขร.1 / พขร.2 = ลำดับคนขับ (1 หรือ 2) ช่องแรกคือคนโหลด"""
    n = _n(v)
    return int(n) if n in (1, 2) else None


def parse_pump_open(raw, name):
    """-> {date, round, sheet, head, trips:[...], vehicles:[...]}
    เที่ยว = แถวที่มีลำดับเป็นตัวเลข + ปลายทาง / รถรอจัด = แถวที่มีเบอร์รถ แต่ไม่มีลำดับ (อยู่ข้างล่าง)"""
    from openpyxl import load_workbook

    from .jobs import _title_info
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        raise AppError("ตารางปั๊มต้องเป็นไฟล์ .xlsx (ไฟล์นี้เปิดไม่ได้)")
    try:
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True, max_row=3000)]
            i, col = _pump_header(rows)
            if i is None:
                continue
            title = " ".join(_t(x) for r in rows[:i] for x in r if x not in (None, ""))
            _, rn, dt = _title_info([name])
            _, rt, dtt = _title_info([title])
            d, rnd = dt or dtt, rn or rt or "1"
            head = [re.sub(r"\s", "", _t(x)) for x in rows[i]]
            pick = next((j for j, x in enumerate(head) if x == "จุดรับงาน"), None)
            slots = [j for j, x in enumerate(head) if re.fullmatch(r"[1-9](\.0)?", x)]
            k = {x: next((j for j, h in enumerate(head) if h == x), None) for x in ("พขร.1", "พขร.2", "ทะเบียน")}
            if not d:
                raise AppError(f'ไฟล์ "{name}" ไม่มีวันที่ (ในชื่อไฟล์ / หัวกระดาษ)')
            g = lambda r, j: r[j] if j is not None and j < len(r) else None  # noqa: E731
            trips, veh, cur = [], [], ""
            for n, r in enumerate(rows[i + 1:], start=i + 2):
                seq, dest, vno = _t(g(r, col["seq"])), _t(g(r, col["dest"])), _vno(g(r, col["vno"]))
                depot = _t(g(r, col.get("depot")))
                n1, n2 = _t(g(r, col.get("n1"))), _t(g(r, col.get("n2")))
                n1, n2 = ("" if x in ("0", "0.0") else x for x in (n1, n2))
                tl = _fmt(parse_when(g(r, col.get("tload")), d))
                ns = sum(1 for j in slots if (_n(g(r, j)) or 0) > 0)
                if re.fullmatch(r"\d+(\.0+)?", seq) and split_dest(dest):
                    lt = _pdt(tl) if tl else None
                    m = SLOT_RE.search(dest)
                    trips.append({"row": n, "depot": depot or cur, "seq": str(int(float(seq))), "tload": tl,
                                  "tpump": _fmt(parse_when(g(r, col["tpump"]), d, after=lt)), "raw": re.sub(r"\s+", " ", dest).strip(),
                                  "dests": split_dest(dest), "org": _origin(g(r, pick)), "vno": vno, "n1": n1, "n2": n2,
                                  "k1": _k12(g(r, k["พขร.1"])), "k2": _k12(g(r, k["พขร.2"])), "vslots": ns, "vol": [int(_n(g(r, j)) or 0) for j in slots], "pick": _t(g(r, pick)), "plate": _t(g(r, k["ทะเบียน"])),
                                  "urgent": "ด่วน" in dest, "hold": bool(re.search(r"รอ\s*แก้ไข", dest)),
                                  "slots": int(m[1]) if m else 0})
                elif vno and re.search(r"\d", vno) and not re.search(r"\d", seq):
                    veh.append({"row": n, "vno": vno, "tload": tl, "n1": n1, "n2": n2, "nd": _ndrivers(n1, n2),
                                "k1": _k12(g(r, k["พขร.1"])), "k2": _k12(g(r, k["พขร.2"])), "slots": ns, "vol": [int(_n(g(r, j)) or 0) for j in slots], "plate": _t(g(r, k["ทะเบียน"])), "note": dest[:40]})
                elif seq and not re.search(r"\d", seq) and len(seq) <= 20:
                    cur = depot or seq
            return {"v": PUMP_VER, "date": d, "round": rnd, "sheet": ws.title, "title": title[:200], "trips": trips, "vehicles": veh,
                    "cols": {"tload": col.get("tload"), "dest": col["dest"], "vno": col["vno"], "k1": k["พขร.1"], "k2": k["พขร.2"]}}
    finally:
        wb.close()
    raise AppError("ไม่พบตารางปั๊มในไฟล์นี้ (ต้องมีหัว ลำดับ / เวลาถึงปั๊ม / ปลายทาง / เบอร์รถ)")


def _pump():
    """ตารางปั๊มที่อัพไว้ / ไฟล์ที่อัพก่อนเก็บข้อมูลรถของแถวเที่ยว -> อ่านจากไฟล์จริงซ้ำ"""
    pump, at = _load("dsp_pump")
    if pump and pump.get("v") != PUMP_VER:
        r = db.one("select info from tms_store where k='dsp_pump'")
        pump = {**parse_pump_open(base64.b64decode(pump["b64"]), str_(r["info"].get("name"))), "b64": pump["b64"]}
    return pump, at


def _sheet_rows(raw, title):
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    try:
        return [list(r) for r in wb[title].iter_rows(values_only=True, max_row=3000)]
    finally:
        wb.close()


def upload_pump(user, name, b64, sh=None):
    _guard(user)
    try:
        raw = base64.b64decode(str_(b64), validate=True)
    except ValueError:
        raise AppError("ไฟล์ส่งมาไม่ครบ ลองอัพใหม่")
    if not raw or len(raw) > MAX_PUMP:
        raise AppError("ไฟล์ตารางปั๊มว่าง หรือใหญ่เกิน 3 MB")
    p = parse_pump_open(raw, str_(name))
    if not p["trips"]:
        raise AppError("ไม่พบเที่ยวในตารางปั๊ม (แถวที่มีลำดับ + ปลายทาง)")
    open_ = [t for t in p["trips"] if not t["vno"]]
    info = {"name": str_(name)[:150], "date": p["date"], "round": p["round"], "trips": len(p["trips"]), "open": len(open_),
            "vehicles": len(p["vehicles"]), "nd1": sum(1 for v in p["vehicles"] if v["nd"] == 1),
            "nd2": sum(1 for v in p["vehicles"] if v["nd"] >= 2)}
    _save("dsp_pump", {**p, "b64": base64.b64encode(raw).decode()}, info, user)
    ar = archive_table(user, TAB_PUMP, _sheet_rows(raw, p["sheet"]), "ตารางปั๊ม (จัดรถ)", info["name"], info["trips"], p["date"], p["round"], sh)
    return {**state(user), "archive": ar}


def state(user):
    _guard(user)
    out = {"storeUrl": f"https://docs.google.com/spreadsheets/d/{config.TMS_STORE_SHEET_ID}/edit" if config.TMS_STORE_SHEET_ID else "",
           "posUrl": f"https://docs.google.com/spreadsheets/d/{config.POS_SHEET_ID}/edit", "tripUrl": f"https://docs.google.com/spreadsheets/d/{config.TRIP_SHEET_ID}/edit", "svc": config.service_account_email()}
    for k in ("dsp_km", "dsp_pump"):
        r = db.one("select at, by, info from tms_store where k=%s", (k,))
        out[k[4:]] = {**(r["info"] or {}), "at": str_(r["at"])[:16], "by": str_(r["by"])} if r else None
    return out


def _now():
    return datetime.now(TZ).replace(tzinfo=None, second=0, microsecond=0)


def vehicle_types():
    """{เบอร์รถ: ประเภท} จากชีตข้อมูลรถ (ที่แอปดึงไว้)"""
    col = master_cfg("vehicles")[0]["COL"]
    a, b = col.get("VNO"), col.get("VTYPE")
    if not a or not b:
        return {}
    return {_vno(r["cells"][a - 1]): re.sub(r"\s", "", str_(r["cells"][b - 1])) for r in read_master("vehicles")["rows"]}


# ===================== พิกัดรถ =====================
POS_COLS = {"vno": ("เบอร์รถ",), "km": ("KMจากปัจจุบันถึงฟลีต", "KMปัจจุบันถึงฟลีตSR"),
            "eta": ("เวลาเดินทางถึงฟลีต", "เวลาเดินทางถึงฟลีตSR"), "loc": ("LocalLocation",),
            "lat": ("Latitude",), "lng": ("Longitude",), "gps": ("GPSDateTime",), "park": ("จอดชม.:นาที", "จอดชม.-นาที"), "since": ("เวลาจอดเริ่มต้น",), "depot": ("ถึงจุดรับน้ำมัน", "เวลาถึงจุดโหลด"),
            "plant": ("เข้าโรงจ่ายแล้ว",), "enter": ("เวลาเข้าโรงจ่าย",)}


REST_COLS = {"vno": "เบอร์รถ", "now": "ตอนนี้", "since": "ตั้งแต่", "loc": "สถานที่", "used": "ขับในรอบนี้", "cont": "ขับต่อเนื่อง",
             "from": "พักยาวล่าสุดเริ่ม", "to": "พักยาวล่าสุดถึง", "where": "พักยาวที่", "at": "GPSล่าสุด"}


def _dmy(v):
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4}),?\s*(\d{1,2}):(\d\d)", v)
    return datetime(int(m[3]), int(m[2]), int(m[1]), int(m[4]), int(m[5])) if m else None


def parse_positions(rows, now):
    """แท็บ DATA -> {เบอร์รถ: {back: เวลาที่จะถึงฟลีต, km, loc, gps, old, atDepot}}"""
    if not rows:
        return {}
    head = [re.sub(r"\s", "", str_(x)) for x in rows[0]]
    col = {f: next((j for j, h in enumerate(head) if h in names), None) for f, names in POS_COLS.items()}
    if col["vno"] is None or col["eta"] is None:
        raise AppError('ชีตพิกัดรถ แท็บ DATA ไม่มีหัว "เบอร์รถ" / "เวลาเดินทางถึงฟลีต" (หัวคอลัมน์อาจถูกเปลี่ยน)')
    g = lambda r, f: str_(r[col[f]]).strip() if col[f] is not None and col[f] < len(r) else ""  # noqa: E731
    out = {}
    for r in rows[1:]:
        v, m = _vno(g(r, "vno")), re.fullmatch(r"(\d+):(\d\d)(?::\d\d)?", g(r, "eta"))
        if not v or not m:
            continue
        at = _dmy(g(r, "gps"))
        # กม. ในชีตเป็นเส้นตรง -> ใช้ระยะถนนแทน (add_road)
        lat, lng = _n(g(r, "lat")), _n(g(r, "lng"))
        km = _n(g(r, "km"))
        km = km if km is not None else (int(m[1]) + int(m[2]) / 60) * SPEED
        out[v] = {"line": km, "at": (lat, lng) if lat and lng else None, "loc": g(r, "loc")[:120],
                  "gps": _fmt(at) if at else "", "old": bool(at and now - at > timedelta(hours=3)) or not at,
                  "park": g(r, "park"), "since": g(r, "since"), "atDepot": bool(g(r, "depot")),
                  "in": [_fmt(x) for x in (_dmy(g(r, "depot")), _dmy(g(r, "enter"))) if x], "entered": bool(_dmy(g(r, "enter"))),
                  "depotAt": _fmt(_dmy(g(r, "depot"))) if _dmy(g(r, "depot")) else "", "enterAt": _fmt(_dmy(g(r, "enter"))) if _dmy(g(r, "enter")) else "",
                  "plant": g(r, "plant").split("/")[0].strip()}
    return out


_road = {}                              # พิกัด (ปัด 3 ตำแหน่ง ~100 ม.) -> กม. ถนนถึงฟลีต / รถส่วนใหญ่จอดนิ่ง ไม่ต้องถามซ้ำ


def _get_json(url, timeout=8):
    with urlopen(Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=timeout) as r:
        return json.load(r)


def _truck(ep, body, get):
    """เส้นทางรถบรรทุกวิ่งถนนสายหลัก (ค่าเดียวกับแท็บเช็คการพ่วง: วัตถุอันตราย + เลี่ยงถนนเล็ก)"""
    body = {**body, "costing": "truck", "costing_options": {"truck": {"hazmat": True, "low_class_penalty": 600}}, "units": "kilometers"}
    return get(f"{VALHALLA}{ep}?json=" + quote(json.dumps(body, separators=(",", ":"))))


def road_km(points, get=_get_json, budget=20, wait=1.0):
    """กม. ถนนจริงจากแต่ละจุดถึงฟลีต -> [กม. หรือ None]
    1. ตารางรถบรรทุกครั้งเดียว (บริการฟรีให้ไม่เกิน 150 กม.) 2. จุดที่ไกลกว่านั้นขอเส้นทางรถบรรทุกทีละจุด
    3. หมดเวลา / บริการไม่ว่าง = ระยะถนนแบบรถยนต์ (OSRM)"""
    key = [(round(a, 3), round(b, 3)) for a, b in points]
    todo = sorted({k for k in key if k not in _road})
    end = time.monotonic() + budget
    loc = lambda k: {"lat": k[0], "lon": k[1]}  # noqa: E731
    near = [k for k in todo if _line_km(k, FLEET) < 145][:50]
    try:
        if near:
            m = _truck("sources_to_targets", {"sources": [loc(k) for k in near], "targets": [loc(FLEET)]}, get)
            for k, x in zip(near, m.get("sources_to_targets") or []):
                if x and x[0].get("distance"):
                    _road[k] = x[0]["distance"]
        for k in todo:
            if k in _road:
                continue
            if time.monotonic() > end:
                break
            time.sleep(wait)                     # บริการฟรี: ไม่เกิน 1 ครั้ง/วินาที
            _road[k] = _truck("route", {"locations": [loc(k), loc(FLEET)], "directions_type": "none"}, get)["trip"]["summary"]["length"]
    except (OSError, ValueError, KeyError, TypeError):
        pass
    car, left = {}, [k for k in todo if k not in _road][:90]
    if left:
        try:
            d = get(OSRM + ";".join(f"{b},{a}" for a, b in [*left, FLEET]) + f"?destinations={len(left)}&annotations=distance").get("distances") or []
            car = {k: x[0] / 1000 for k, x in zip(left, d) if x and x[0] is not None}
        except (OSError, ValueError):
            pass
    return [_road.get(k) or car.get(k) for k in key]


def add_road(pos, vnos, now, notes, road=None):
    """เติม km (ถนน) และ back = เวลาที่น่าจะถึงฟลีต ของรถที่จะจัด"""
    want = [v for v in vnos if v in pos]
    far = [v for v in want if pos[v]["at"] and pos[v]["line"] > 2]     # อยู่ที่ฟลีตแล้วไม่ต้องหาเส้นทาง
    got = dict(zip(far, (road or road_km)([pos[v]["at"] for v in far]))) if far else {}
    if any(x is None for x in got.values()):
        notes.append(f"หาระยะถนนจากแผนที่ไม่ได้ {sum(1 for x in got.values() if x is None)} คัน ใช้ระยะตรง × {ROAD_FACTOR} แทน")
    for v in want:
        p = pos[v]
        km = p["line"] if p["line"] <= 2 else got.get(v) or p["line"] * ROAD_FACTOR
        p["km"] = round(km)
        p["back"] = now + timedelta(minutes=round(km / SPEED * 60))


_load_km = {}                           # (ต้นทาง, พิกัด) -> กม. ถนนถึงจุดโหลด


def load_km(points, org, get=_get_json, wait=1.0):
    """กม. ถนนจากแต่ละจุดถึงจุดโหลด -> [กม. หรือ None] ขอครั้งเดียวทั้งชุด: รถบรรทุกในระยะที่บริการให้ ที่เหลือใช้ถนนแบบรถยนต์"""
    to = LOADS[org][0]
    key = [(org, round(a, 3), round(b, 3)) for a, b in points]
    todo = sorted({k for k in key if k not in _load_km})
    near = [k for k in todo if _line_km(k[1:], to) < 145][:50]
    try:
        if near:
            time.sleep(wait)
            m = _truck("sources_to_targets", {"sources": [{"lat": a, "lon": b} for _, a, b in near], "targets": [{"lat": to[0], "lon": to[1]}]}, get)
            for k, x in zip(near, m.get("sources_to_targets") or []):
                if x and x[0].get("distance") is not None:
                    _load_km[k] = x[0]["distance"]
    except (OSError, ValueError, KeyError, TypeError):
        pass
    left = [k for k in todo if k not in _load_km][:90]
    car = {}
    if left:
        try:
            d = get(OSRM + ";".join(f"{b},{a}" for a, b in [*(k[1:] for k in left), to]) + f"?destinations={len(left)}&annotations=distance").get("distances") or []
            car = {k: x[0] / 1000 for k, x in zip(left, d) if x and x[0] is not None}
        except (OSError, ValueError, AttributeError):
            pass
    return [_load_km.get(k, car.get(k)) for k in key]


def add_load(pos, vnos, orgs, now, road=None):
    """เติม eta {ต้นทาง: เวลาที่ถึงจุดโหลดได้ถ้าตรงมาเลย} / leg {ต้นทาง: นาทีจากฟลีต} / here [ต้นทางที่รถอยู่ตอนนี้]"""
    want = [v for v in vnos if v in pos]
    for v in want:
        pos[v].update(eta={}, leg={}, here=[])
    t0 = time.monotonic()
    for org in orgs:
        to, word = LOADS[org]
        far = [v for v in want if pos[v]["at"] and pos[v]["line"] > HOME_KM]
        pts = [FLEET] + [pos[v]["at"] for v in far]
        ks = (road or load_km)(pts, org) if time.monotonic() - t0 < 20 else [None] * len(pts)      # บริการแผนที่ช้า: ใช้ระยะตรง ดีกว่าหมดเวลา
        ks = [k if k is not None else _line_km(x, to) * ROAD_FACTOR for k, x in zip(ks, pts)]
        got = dict(zip(far, ks[1:]))
        for v in want:
            p = pos[v]
            if (p["at"] and _line_km(p["at"], to) <= AT_LOAD_KM) or (word in p["loc"].split("/")[0] and re.match("โรงจ่าย|ลานจอด", p["loc"])):
                p["here"].append(org)
            p["leg"][org] = round(ks[0] / SPEED * 60)
            p["eta"][org] = _fmt(now + timedelta(minutes=round(got.get(v, p["km"] + ks[0]) / SPEED * 60)))


def arrive(t, v, now, live, since):
    """รถคันนี้ถึงจุดโหลดของเที่ยวนี้จริงกี่โมง -> {s: at ถึงแล้ว / home รออยู่ฟลีต / go กำลังมา / none, t: เวลา, d: นาทีเทียบเวลาโหลด (+ = ช้า), lv, x: คำอธิบาย}
    live = ใช้พิกัดตอนนี้ได้ / since = เวลาอัพตารางปั๊ม (รถที่ระบบเพิ่งจัดให้: เวลาเข้าคลังก่อนหน้านั้นเป็นของเที่ยวอื่น)"""
    none = lambda x: {"s": "none", "t": "", "d": None, "lv": "", "x": x}  # noqa: E731
    p, tl, org = v.get("pos"), _pdt(t["tload"]) if t["tload"] else None, t["org"]
    if not p:
        return none("ไม่มีพิกัด")
    if not tl or "eta" not in p:
        return none("ไม่มีเวลาโหลด" if not tl else "ไม่มีพิกัด")

    def out(s, at, x):
        d = round((at - tl).total_seconds() / 60) if at else None
        lv = "ok" if d is None else "bad" if d > LATE_OK else "warn" if s != "at" and d > -30 else "ok"
        return {"s": s, "t": _fmt(at) if at else "", "d": d, "lv": lv, "x": x}
    kept, here = v.get("trip") == t["row"], org in p["here"] and not p["old"]
    lo, hi = tl - timedelta(hours=ARR_BEFORE), min(now, tl + timedelta(hours=ARR_AFTER))
    ins = [] if p["plant"] and LOADS[org][1] not in p["plant"] else [x for x in map(_pdt, p["in"]) if lo <= x <= hi and (kept or x >= since)]
    # มีแต่เวลาถึงลานจอด และตอนนี้ไม่อยู่แล้ว ก่อนเวลาโหลด = แวะแล้วกลับออกมา ยังไม่นับว่าถึง
    if ins and (here or tl <= now or p["entered"]):
        return out("at", min(ins), "เวลาที่ชีตพิกัดบันทึกว่าเข้าจุดโหลด")
    busy = p.get("jobs")                          # งานก่อนหน้ายังไม่จบ: ที่อยู่ตรงนี้เป็นของงานนั้น
    if live and here and not busy:
        return out("at", None, "ตอนนี้รถอยู่ที่จุดโหลด แต่อาจยังเป็นของเที่ยวก่อนหน้า" if not kept or p["in"] else "ตอนนี้รถอยู่ที่จุดโหลด")
    if not live:
        return none("ไม่มีเวลาเข้าคลัง")
    if p["old"] and not busy:
        return none("พิกัดเก่า")
    if not p.get("back"):
        return none("ไม่มีเวลากลับ")
    if kept and tl <= now and p["km"] > 15:
        return none("ไม่พบเวลาเข้าคลัง")
    b = p["back"] if isinstance(p["back"], datetime) else _pdt(p["back"])
    at = ready({"back": b, "pos": p}, org)
    if p["km"] <= HOME_KM and not busy:
        return out("home", at, "รถอยู่ที่ฟลีต เวลานี้คือถึงจุดโหลดได้เร็วสุด")
    if at < b + timedelta(hours=PREP):
        return out("go", at, "รถอยู่ใกล้จุดโหลดแล้ว คิดแบบตรงไปเลย ÷ 40 กม./ชม.")
    if busy:
        return out("go", at, f"ยังไม่จบ{p['out']} น่าจะกลับถึงฟลีต {_fmt(b)[-5:]} น. + {PREP} ชม. ถึงจุดโหลด")
    return out("go", at, ("ยังไปส่งเที่ยวก่อนอยู่ " if p.get("out") else "") + f"น่าจะกลับถึงฟลีต {_fmt(b)[-5:]} น.{_rest(p)} + {PREP} ชม. ถึงจุดโหลด")


def place(loc):
    """ชื่อที่สั้นๆ จากช่อง LocalLocation: ชื่อสถานที่หน้าเครื่องหมาย / หรือ อำเภอ + จังหวัด"""
    a = loc.split("/")[0].strip() if "/" in loc else ""
    if a and not a.isdigit():
        return a
    m = re.search(r"อำเภอ(\S+) จังหวัด(\S+)", loc)
    b = re.search(r"เขต(\S+) กรุงเทพ", loc)
    return f"อ.{m[1]} จ.{m[2]}" if m else f"เขต{b[1]} กทม." if b else loc.strip()[:40]


def status(p, org):
    """ช่อง "สถานะรถปัจจุบัน" (Got 2026-12-26 แสดงในแอปเท่านั้น): ตอนนี้รถทำอะไร อยู่ที่ไหน -> {s, x: ข้อความหลัก, at: สถานที่, t: ตั้งแต่กี่โมง, gps}
    วิ่ง/จอด มาจากแท็บ "บันทึกจอดรถ" ที่จดทุก 5 นาที / รถที่ไม่มีในแท็บนั้น บอกได้แค่ว่าอยู่ที่ไหน"""
    if not p:
        return {"s": "none", "x": "ไม่มีพิกัด", "at": "", "t": "", "gps": ""}
    q = {"at": place(p["loc"]), "t": "", "gps": p["gps"]}
    if p["old"]:
        return {**q, "s": "old", "x": "GPS ไม่ส่ง"}
    rl = p.get("real") or {}
    stop = rl.get("since", "") if rl.get("stop") and rl.get("seen") else ""        # จอดอยู่ก่อนเริ่มจด = ไม่รู้เวลาเริ่ม
    if p["loc"].startswith("โรงจ่าย"):
        return {**q, "s": "plant", "x": "อยู่ในโรงจ่าย"}
    if rl.get("run"):
        return {**q, "s": "run", "x": "กำลังวิ่ง"}
    if p["km"] <= HOME_KM:
        since = _dmy(p.get("since", ""))
        return {**q, "s": "home", "x": "จอดอยู่ฟลีต", "t": _fmt(since) if since else stop}
    if org in p.get("here", ()):
        return {**q, "s": "load", "x": "อยู่จุดโหลด", "t": stop}
    return {**q, "s": "stop", "x": "จอดอยู่", "t": stop} if rl.get("stop") else {**q, "s": "at", "x": "อยู่นอกฟลีต"}


def gate(t, v, now, since):
    """ช่อง "สถานะเข้าโรงจ่าย" ของเที่ยวนี้ (Got 2026-12-26 แสดงในแอปเท่านั้น) จากช่อง เข้าโรงจ่ายแล้ว / เวลาเข้าโรงจ่าย / ถึงจุดรับน้ำมัน ในชีตพิกัด
    -> {s: in อยู่ข้างใน / done เข้าแล้วและออกมาแล้ว / wait รอเข้า / no ยังไม่เข้า / none ไม่ทราบ, t: เวลา, x: ข้อความเล็ก, lv}
    นับเวลาเป็นของเที่ยวนี้ด้วยช่วงเดียวกับ arrive()"""
    p, tl, org = v.get("pos"), _pdt(t["tload"]) if t["tload"] else None, t["org"]
    if not p or not tl:
        return {"s": "none", "t": "", "x": "ไม่มีพิกัด" if not p else "ไม่มีเวลาโหลด", "lv": ""}
    name = LOADS.get(org, ((), ""))[1]
    lo, hi, kept = tl - timedelta(hours=ARR_BEFORE), min(now, tl + timedelta(hours=ARR_AFTER)), v.get("trip") == t["row"]
    ent, dep = (_pdt(p[k]) if p.get(k) else None for k in ("enterAt", "depotAt"))
    mine = lambda x: bool(x and lo <= x <= hi and (kept or x >= since))  # noqa: E731
    right = not p["plant"] or name in p["plant"]
    plant = re.sub(r"^โรงจ่าย\s*", "", p["plant"])
    inside = not p["old"] and p["loc"].startswith("โรงจ่าย") and name in p["loc"]
    if mine(ent) and right:
        return {"s": "in" if inside else "done", "t": _fmt(ent), "x": plant if inside else "ออกจากโรงจ่ายแล้ว" if not p["old"] else plant, "lv": "ok"}
    if inside:
        return {"s": "in", "t": "", "x": "อาจเป็นเที่ยวก่อน", "lv": ""}
    lateby = f"เลยเวลาโหลด {_hm(_hours(tl, now))}" if now > tl else ""
    if p.get("jobs"):                            # งานก่อนหน้ายังไม่จบ = ยังไม่เริ่มเที่ยวนี้แน่
        return {"s": "no", "t": "", "x": lateby or f"ยังไม่จบ{p['out']}", "lv": "warn" if lateby else ""}
    if not p["old"] and org in p.get("here", ()):
        return {"s": "wait", "t": _fmt(dep) if mine(dep) and right else "", "x": lateby or ("" if mine(dep) else "อาจเป็นเที่ยวก่อน"), "lv": "warn" if lateby else ""}
    # ชีตพิกัดล้างเวลาทุกวัน 21:00 เที่ยวที่โหลดก่อนนั้นจึงไม่มีเวลาให้ดูแล้ว
    wipe = now.replace(hour=WIPE_H, minute=0, second=0, microsecond=0)
    wipe -= timedelta(days=now < wipe)
    if not (ent and ent >= lo and right) and tl <= wipe + timedelta(hours=2) and now > tl:
        return {"s": "none", "t": "", "x": f"ชีตล้างเวลา {WIPE_H}:00 น.", "lv": ""}
    if p["old"]:
        return {"s": "none", "t": "", "x": "GPS ไม่ส่ง", "lv": ""}
    prev = f"ล่าสุดเข้า{'' if right else ' ' + plant} {_fmt(ent)[-5:]} ({ent.day}/{ent.month})" if ent else ""
    return {"s": "no", "t": "", "x": lateby or prev, "lv": "warn" if lateby else ""}


def drive_on(h, used=0, rested=0):
    """ขับ 1 คน: ต้องขับ h ชม. โดยขับไปแล้ว used ชม. และพักสะสมแล้ว rested ชม. ในรอบนี้ -> (ชม. รวมเวลาพัก, ชม. ที่ขับไปแล้วในรอบล่าสุด, ชม. พักสะสมที่ยังไม่ได้ใช้)
    ครบ 10 ชม. ขับ = พักเฉพาะที่ยังขาดจาก 10 ชม. แล้วเริ่มรอบใหม่ / ขับต่อกี่ ชม. พักสะสมลดลงเท่านั้น (พักเมื่อคืนแล้วขับทั้งวัน = ไม่เหลือให้หัก)"""
    if rested >= DRIVE_STOPS[-1][1]:
        used = rested = 0
    total, pos = 0, used
    while h > 1e-6:
        stop, rest = next((x for x in DRIVE_STOPS if pos < x[0] - 1e-6), (pos, DRIVE_STOPS[-1][1]))
        step = min(h, stop - pos)
        total, pos, h, rested = total + step, pos + step, h - step, max(0, rested - step)
        if h > 1e-6:
            total += rest
            if stop >= DRIVE_STOPS[-1][0]:
                total, pos, rested = total - rested, 0, 0
    return total, pos, rested


def drive(h, used=0, rested=0):
    return drive_on(h, used, rested)[:2]


def bank(rested, h, yard=False, full=DRIVE_STOPS[-1][1]):
    """พักสะสมหลังจอดอีก h ชม. (ยังไม่ครบ 10 ชม. ในครั้งเดียว)"""
    return rested + h if yard or h >= PART_H or rested and rested + h >= full else rested


def _in_cycle(h):
    """ขับมาแล้วทั้งหมด h ชม. -> อยู่ ชม. ที่เท่าไรของรอบ 10 ชม."""
    return drive(h)[1] if h > 0 else 0


def _rest(p):
    return f" รวมคนขับ 1 คนพักระหว่างทาง {_hm(p['rest'])}" if p.get("rest", 0) >= .5 else ""


def _start(x):
    return _pdt(f"{x['d']} {x['t']}") if x["t"] and x["t"] != "00:00" else None


def duty(p, x, now):
    """ขับ 1 คน จากเที่ยวล่าสุดของเขา x (ก่อนวันที่จัด) + พิกัด p -> (เวลากลับถึงฟลีตที่รวมพักแล้ว, ชม. ที่ขับไปแล้วในรอบตอนถึงฟลีต, เริ่มพักตั้งแต่, ชม. พักสะสมก่อนหน้านั้น)"""
    t, back = _start(x) if x else None, p["back"] if p and not p["old"] else None
    away = p["km"] / SPEED if back and p["km"] > HOME_KM else 0
    r = _known(p)
    if back and r:                                # มีเวลาจอดจริงจาก GPS: พักที่ไหนก็นับ (Got 2026-12-26)
        stop = max(0, _hours(_pdt(r["since"]), now)) if r["stop"] else 0
        had = r.get("bank", 0)
        if not away:
            return back, r["used"], _pdt(r["since"]) if r["stop"] else now, had
        # ครบรอบแล้วและกำลังจอดอยู่ = จอดต่อจนครบ 10 ชม. จึงนับช่วงที่จอดอยู่ทั้งหมด
        h, used, left = drive_on(away, r["used"], had + stop if r["used"] >= DRIVE_STOPS[-1][0] else bank(had, stop))
        back = (back + timedelta(hours=h - away)).replace(second=0, microsecond=0)
        return back, used, back, left
    full = 2 * x["km"] / SPEED if t and x["km"] else 0
    # เที่ยวนานแล้ว (วิ่งครบพร้อมพัก + 12 ชม. ก็ยังไม่ถึงตอนนี้) = ไม่รู้ว่าขับมาแล้วเท่าไร เริ่มนับใหม่
    fresh = not full or now > t + timedelta(hours=drive(full)[0] + 12)
    done = 0 if fresh else _in_cycle(max(0, full - away))
    if back and away:
        h, used = drive(away, done)
        back = back + timedelta(hours=h - away)
        return back.replace(second=0, microsecond=0), used, back, 0
    if back:
        since = _dmy(p.get("since", "")) or now
        return back, 0 if fresh else _in_cycle(full), min(since, now), 0
    return back, 0 if fresh else _in_cycle(full), None if fresh else t + timedelta(hours=drive(full)[0]), 0


def over(v):
    """ขับ 1 คน: ตอนนี้ขับเกินรอบแล้วหรือยัง จากเวลาจริงใน GPS (เผื่อ 15 นาที) เตือนอย่างเดียว"""
    r = (v.get("pos") or {}).get("real")
    if not r or v["nd"] != 1 or r["stop"] or (v.get("before") or {}).get("same") is False:      # คนอื่นขับรถคันนี้อยู่ = ไม่ใช่เวลาขับของเขา
        return []
    if r["used"] > DRIVE_STOPS[-1][0] + .25:
        had = r.get("bank", 0)
        return [["warn", f"GPS: ขับมาแล้ว {_hm(r['used'])} " + (f"พักสะสม {_hm(had)} ยังขาดอีก {_hm(DRIVE_STOPS[-1][1] - had)}" if had else "ยังไม่ได้จอดพัก 10 ชม."), "พักไม่พอ (GPS)"]]
    if r["cont"] > DRIVE_STOPS[0][0] + .25:
        return [["warn", f"GPS: ขับต่อเนื่อง {_hm(r['cont'])} ยังไม่ได้จอดพัก 30 นาที", "พักไม่พอ (GPS)"]]
    return []


def ready(v, org):
    """เวลาที่รถพร้อมที่จุดโหลด: กลับถึงฟลีต + PREP ชม. / รถที่จอดฟลีตอยู่แล้วนับจากเวลาที่เริ่มจอด (ไม่เร็วกว่าขับไปตอนนี้) / รถที่อยู่ใกล้จุดโหลดแล้ว = ตรงไปเลย"""
    if not v.get("back"):
        return None
    p = v.get("pos") or {}
    eta = _pdt((p.get("eta") or {}).get(org, "")) if p.get("eta") else None
    if eta and not p.get("out"):
        if org in p["here"] or eta < v["back"] + timedelta(minutes=5) and p["km"] <= 25:
            return eta
        if p["km"] <= HOME_KM:
            since = _dmy(p.get("since", ""))
            return max(eta, since + timedelta(hours=PREP)) if since else eta
    return v["back"] + timedelta(hours=PREP)


def last_crew(me, h, mine):
    """รอบก่อนของรถคันนี้ ใครขับ (Got 2026-12-28 "ต้องไปเช็คด้วยว่ารอบก่อนหน้าคนเดียวกันรึป่าว")
    -> {job: "28/12 ปลายทาง", same: คนเดียวกัน / False คนละคน / None ไม่มีชื่อ, n: รอบนั้นขับกี่คน} / ไม่มีรอบก่อน = None
    h = ประวัติจากไฟล์ KM + ชีตรายงาน, mine = เที่ยวในชีตรายงาน (มีเที่ยวที่ไม่รู้ กม. ด้วย)"""
    a = [(f"{x['d']} {x['t']}", x["ref"], x["who"], x["to"]) for x in h[-3:]] + [(x["load"], x["ref"], {pkey(n) for n in x["who"]}, "+".join(s[0] for s in x["st"])) for x in mine[-3:]]
    if not a:
        return None
    at, ref, _, to = max(a, key=lambda x: x[0])
    who = set().union(*(x[2] for x in a if x[1] == ref))
    return {"job": f"{int(at[8:10])}/{int(at[5:7])} {to}".strip(), "same": bool(who & me) if who and me else None, "n": len(who)}


def outbound(p, trips, now, single=False):
    """GPS บอกแค่ระยะห่าง ไม่บอกว่ากำลังไปส่งหรือกลับ -> ดูเที่ยวล่าสุดใน KM: ถ้าเวลายังไม่พอถึงปั๊ม = ยังไปไม่ถึง
    -> เวลากลับอย่างเร็ว = เวลาออก + ไป-กลับ ÷ 40"""
    if not trips or p["line"] <= 15 or not p["back"]:
        return None
    x = trips[-1]
    t = _start(x)
    h = lambda k: drive(k / SPEED)[0] if single else k / SPEED  # noqa: E731
    if not t or not x["km"] or t > now or now >= t + timedelta(hours=h(x["km"])):
        return None
    b = (t + timedelta(hours=h(2 * x["km"]))).replace(second=0, microsecond=0)
    return b if b > p["back"] else None


def _pos_snap(pat):
    """พิกัดที่ใช้จัดรอบล่าสุด (ไม่เกิน 30 นาที) ใช้ตอนเปลี่ยนรถเอง จะได้ไม่ต้องอ่านชีตและหาเส้นทางใหม่ทุกครั้ง"""
    x, at = _load("dsp_pos")
    t = _pdt(at) if x else None
    if not t or x.get("pump") != pat or abs(_now() - t) > timedelta(minutes=30):
        return None, None
    return {v: {**p, "back": _pdt(p["back"])} for v, p in x["pos"].items()}, x.get("jobs")


def read_positions(notes, sh=None, now=None):
    now = now or _now()
    try:
        sh = sh or Sheets(config.POS_SHEET_ID)
        return parse_positions(sh.get(config.POS_TAB, "A1:R3000"), now)
    except SheetsError as e:
        s = str(e)
        notes.append("อ่านชีตพิกัดรถไม่ได้ จึงยังไม่ได้เช็คว่ารถกลับมาทันโหลดไหม — " +
                     (f"แชร์ชีต \"สถานะรถ real-time\" ให้ {config.service_account_email() or 'บัญชีบริการของระบบ'} เป็นผู้มีสิทธิ์อ่าน แล้วกดจัดรถใหม่"
                      if "(403)" in s or "(404)" in s else s[:200]))
    except AppError as e:
        notes.append(f"{e} จึงยังไม่ได้เช็คพิกัด")
    return None


def _clock(v):
    m = re.fullmatch(r"(\d+):(\d\d)", v)
    return int(m[1]) + int(m[2]) / 60 if m else None


def parse_stops(rows):
    """แท็บ "ประวัติการจอด" (เบอร์รถ, จอดตั้งแต่, ถึง, นาน, สถานที่) -> {เบอร์รถ: [(ตั้งแต่, ถึง, สถานที่)]} ข้ามแถวที่อ่านไม่ได้"""
    out = {}
    for r in rows:
        r = [str_(x).strip() for x in r] + [""] * 5
        v, a, b = _vno(r[0]), _dmy(r[1]), _dmy(r[2])
        if v and a and b and b > a:
            out.setdefault(v, []).append((a, b, r[4]))
    return out


def part_rest(r, stops, now):
    """การจอดหลังพักยาวครั้งล่าสุด -> (ชม. พักสะสมของรอบนี้, ชม. ที่ขับหลังพักสะสมครบ 10 ชม. / ยังไม่เคยครบ = None)  ไม่นับการจอดที่กำลังจอดอยู่ และการจอดในโรงจ่าย (กำลังโหลด)"""
    t, end = _pdt(r["long"]["to"]) if r["long"] else None, _pdt(r["since"]) if r["stop"] else now
    if not t:
        return 0, None
    had, ran = 0, None
    for a, b, loc in sorted({x for x in stops if x[0] >= t and x[1] <= end}):
        gap = max(0, _hours(t, a))
        had, ran = max(0, had - gap), ran if ran is None else ran + gap
        if not re.match("โรงจ่าย|จุดดันน้ำมัน", loc):
            had = bank(had, _hours(a, b), bool(re.search("ขนส่งฟรีต", loc)), REST_FULL)
        if had >= REST_FULL:
            had, ran = 0, 0
        t = b
    gap = max(0, _hours(t, end))
    return max(0, had - gap), None if ran is None else ran + gap


def parse_rest(rows, now, stops=None):
    """แท็บ "บันทึกจอดรถ" (apps-script/rest_log.gs จดทุก 5 นาที) -> {เบอร์รถ: {stop: จอดอยู่ไหม, since, loc, used, cont: ชม. ที่ขับ, long: พักยาวล่าสุด, bank: ชม. พักสะสม, at}}
    พักที่ไหนก็นับ (Got 2026-12-26) / ข้ามคันที่ข้อมูลเก่าเกิน 1 ชม. / stops = parse_stops()"""
    head = [re.sub(r"\s", "", str_(x)) for x in rows[0]] if rows else []
    col = {k: head.index(h) for k, h in REST_COLS.items() if h in head}
    if len(col) < len(REST_COLS):
        return {}
    out = {}
    for r in rows[1:]:
        g = lambda k: str_(r[col[k]]).strip() if col[k] < len(r) else ""  # noqa: E731,B023
        v, at, since, used, cont = _vno(g("vno")), _dmy(g("at")), _dmy(g("since")), _clock(g("used")), _clock(g("cont"))
        if not v or not at or not since or used is None or cont is None or now - at > timedelta(hours=1):
            continue
        a, b = _dmy(g("from")), _dmy(g("to"))
        out[v] = {"stop": g("now") == "จอด", "run": g("now") == "วิ่ง", "since": _fmt(since), "loc": g("loc")[:80], "used": used, "cont": cont, "at": _fmt(at),
                  "long": {"from": _fmt(a), "to": _fmt(b) if b else "", "loc": g("where")[:80]} if a else None}
        # เพิ่งออกรถไม่ถึง 15 นาที: การจอดที่เพิ่งจบยังไม่ลงประวัติ อยู่ในช่องข้อมูลระบบ (p = {s, e} เป็น ms)
        try:
            p = json.loads(str_(r[head.index("ข้อมูลระบบ(ห้ามแก้)")])).get("p") or {}
            tail = [(*(datetime(1970, 1, 1, 7) + timedelta(milliseconds=p[k]) for k in ("s", "e")), str_(p.get("loc", "")))]
        except (ValueError, IndexError, KeyError, TypeError, AttributeError, OverflowError):
            tail = []
        had, ran = part_rest(out[v], (stops or {}).get(v, []) + tail, now)
        out[v] |= {"bank": round(had, 2)} | ({"used": round(min(used, ran), 2), "split": True} if ran is not None else {})
    return out


def add_rest(pos, now, sh=None, notes=None):
    """ใส่เวลาจอด/ขับจริงให้พิกัด p["real"] / ยังไม่มีแท็บหรืออ่านไม่ได้ = ใช้แบบประมาณเหมือนเดิม"""
    stops = {}
    try:
        sh = sh or Sheets(config.POS_SHEET_ID)
        rows = sh.get(config.REST_TAB, "A1:K3000")
        try:
            tab = sh.sheet_by_name(config.REST_LOG_TAB)
            n = tab["gridProperties"]["rowCount"] if tab else 0
            stops = parse_stops(sh.get(config.REST_LOG_TAB, f"A{max(2, n - REST_ROWS + 1)}:E{n}")) if n > 1 else {}
        except SheetsError:
            if notes is not None:
                notes.append("อ่านแท็บประวัติการจอดไม่ได้ รอบนี้จึงนับพัก 10 ชม. ใหม่เต็มๆ ยังไม่หักชั่วโมงที่พักไปแล้ว ลองกดจัดรถใหม่อีกครั้ง")
        real = parse_rest(rows, now, stops)
    except SheetsError:
        return
    for v, r in real.items():
        p = pos.get(v)
        if p and not p["old"]:
            p["real"] = r
            # เห็นตอนเริ่มจอดจริงไหม (จอดอยู่ก่อนเริ่มจด = ไม่เห็น ใช้เวลาในชีตพิกัดต่อ)
            r["seen"] = r["run"] or r["stop"] and bool(r["used"] or r["long"])
            if p["line"] <= HOME_KM and r["seen"]:  # คอลัมน์เวลาจอดในชีตพิกัดไม่เริ่มนับใหม่เมื่อรถออกไปแล้วกลับมา
                p["since"] = (_pdt(r["since"]) if r["stop"] else now).strftime("%d/%m/%Y, %H:%M")


def _known(p):
    """เวลาขับจริงของรอบนี้ใช้ได้เมื่อเคยเห็นพักยาวแล้ว (เพิ่งเริ่มบันทึก = ไม่รู้ว่าก่อนหน้านั้นขับมาเท่าไร)"""
    r = p.get("real") if p and not p["old"] else None
    return r if r and r["long"] else None


# ===================== จับคู่ =====================
def assign_min(cost):
    """Hungarian: แถว (เที่ยว) <= คอลัมน์ (รถ) -> คอลัมน์ของแต่ละแถว ผลรวม cost น้อยสุด"""
    n = len(cost)
    if not n:
        return []
    m = len(cost[0])
    inf = float("inf")
    u, v, p, way = [0] * (n + 1), [0] * (m + 1), [0] * (m + 1), [0] * (m + 1)
    for i in range(1, n + 1):
        p[0], j0 = i, 0
        minv, used = [inf] * (m + 1), [False] * (m + 1)
        while True:
            used[j0] = True
            i0, delta, j1 = p[j0], inf, 0
            row = cost[i0 - 1]
            for j in range(1, m + 1):
                if not used[j]:
                    c = row[j - 1] - u[i0] - v[j]
                    if c < minv[j]:
                        minv[j], way[j] = c, j0
                    if minv[j] < delta:
                        delta, j1 = minv[j], j
            for j in range(m + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while j0:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
    out = [None] * n
    for j in range(1, m + 1):
        if p[j]:
            out[p[j] - 1] = j - 1
    return out


def _hours(a, b):
    return (b - a).total_seconds() / 3600


def reach(t, v, nd=None):
    """คาดว่าถึงปั๊มแรกกี่โมง เทียบเวลาถึงปั๊มในไฟล์ (Got 2026-12-28 "คุณต้องดูควบคู่เวลาถึงปั๊มด้วย")
    = เวลาโหลด (หรือเวลาที่รถถึงจุดโหลด ถ้าช้ากว่า) + โหลดน้ำมัน 2:10 ชม. (ค่ากลางเที่ยวจริง) + ขับถึงปั๊มแรก ÷ 40 รวมพักของคนขับ 1 คน
    -> {at, tp: เวลาในไฟล์ (ไม่มีหรือเป็นไปไม่ได้ = None), over: ช้ากี่ ชม. (ลบ = เผื่อ), h: ชม. ขับ, need: ชม. ขับรวมพัก, used, free, had: พักสะสมก่อนโหลด, end/left: ชม. ที่ขับแล้ว/พักสะสมในรอบตอนถึงปั๊ม}"""
    nd = v["nd"] if nd is None else nd
    tl, at, tp = _pdt(t["tload"]), ready(v, t.get("org")), _pdt(t["tpump"]) if t.get("tpump") and not t.get("tight") else None
    start, h = max(tl, at) if at else tl, (t.get("first") or t["km"] or 0) / SPEED
    used, free, had = (*(v.get("duty") or (0, None)), 0)[:3] if nd == 1 else (0, None, 0)
    wait = _hours(free, start) if free else DRIVE_STOPS[-1][1]
    had = bank(had, wait, wait >= PREP + .5)      # จอดที่ฟลีตก่อนโหลด นับถึงเวลาโหลด / แค่แวะแล้วไปโหลดต่อ ไม่นับ
    if max(wait, had) >= DRIVE_STOPS[-1][1]:
        used = had = 0
    need, end, left = drive_on(h, used, had) if nd == 1 else (h, 0, 0)
    x = start + timedelta(hours=jobs.H_YARD + need)
    return {"at": x, "tp": tp, "over": _hours(tp, x) if tp else None, "h": h, "need": need, "used": used, "free": free, "end": end, "had": had, "left": left}


def waiting(t, v, nd=None):
    """รถขับ 2 คน พร้อมแล้วต้องจอดรอกี่ ชม. กว่าจะถึงเวลาโหลดของเที่ยวนี้ / ขับ 1 คน = ได้พัก ไม่นับ, ไม่รู้ว่าพร้อมเมื่อไร = 0
    ไม่นับช่วงที่ยังไม่มีงานให้ใครโหลด (ก่อนงานแรกของไฟล์เกิน PARK_OK ชม.) และช่วงก่อนเวลาที่ทีมตั้งให้รถคันนี้ / รถที่โหลดช้าเมื่อวานต้องได้งานช้าสุดอยู่แล้ว"""
    at = ready(v, t.get("org"))
    if (v["nd"] if nd is None else nd) < 2 or not at or not t["tload"] or (v.get("prev") or {}).get("late"):
        return 0
    lo = [_pdt(t["open"]) - timedelta(hours=PARK_OK)] if t.get("open") else []
    return max(0, _hours(max([at, *lo, *([_pdt(v["tload"])] if v["tload"] else [])]), _pdt(t["tload"])))


def queue(t, v, both=True):
    """คิวงานไกล/ไกลมากของรถขับ 2 คน: ยิ่งได้ไปมากกว่าคันอื่นใน 30 วัน ยิ่งให้คันอื่นไปก่อน -> คะแนน (ไม่ใช่สายยาว หรือไม่ใช่รถปั๊มขับ 2 คน = 0)
    both=False = นับเฉพาะไกลมาก"""
    if t["band"] != "far":
        return 0
    more = lambda k: max(0, v[k][0] - v[k][1]) if v.get(k) else 0  # noqa: E731
    return int(min((more("long") * C_TURN if both else 0) + (min(more("share"), SHARE_MAX) * C_SHARE if kind(t["km"]) == "xfar" else 0), TURN_MAX))


def finish(t, v):
    """เที่ยวนี้กลับถึงฟลีตประมาณกี่โมง: ถึงปั๊มแรก (ไม่ก่อนเวลาในไฟล์) ไปปั๊มไกลสุด แล้วขับกลับ / ยังไม่รวมเวลาลงน้ำมัน (Got 2026-12-28 "ข้ามไปก่อน")"""
    r, km = reach(t, v), t["km"] or 0
    h = (km + max(0, km - (t.get("first") or km))) / SPEED
    return max(r["at"], r["tp"] or r["at"]) + timedelta(hours=drive(h, r["end"], r["left"])[0] if v["nd"] == 1 else h)


def leave(t, v):
    """พขร. ที่ลา/หยุดชนกับเที่ยวนี้ -> [(ชื่อ, สถานะ, วันลา, งานกินเข้าไปในวันลากี่ ชม., ลาตั้งแต่ตอนโหลดไหม)]
    v["off"] = [(ชื่อ, {วัน: สถานะ})] เฉพาะวันที่ไม่ได้ทำงาน"""
    if not v.get("off") or not t["tload"]:
        return []
    tl, end, out = _pdt(t["tload"]), finish(t, v), []
    for n, days in v["off"]:
        for x in sorted(days):
            a = datetime.strptime(x, "%Y-%m-%d")
            if tl < a + timedelta(days=1) and end > a:
                out.append((n, days[x], x, _hours(a, end), tl >= a))
                break
    return out


def pair(t, v, haspos, even=False):
    """คะแนนของคู่ (เที่ยว, รถ) + เหตุผล -> (cost, [[ระดับ, ข้อความ, ป้ายสั้น]])
    even = เทียบรถขับ 2 คนที่จอดต่างกันไม่มาก: คิดคะแนนจอดรอเบาลง และคิดคิวไกล+ไกลมาก (ไม่ใส่ในการจัดรอบแรก เพราะแต้มคิวหลายคันรวมกันจะไปแลกกับเรื่องหนัก เช่น คนขับพักไม่พอ)
    ระดับ: bad แดง / warn เหลือง / info เทา  ป้ายว่าง = ดูได้ในรายละเอียดเท่านั้น"""
    c, w = 0, []
    b, h = t["band"], v["hist"]
    sr, low = v.get("vtype") == SR_TYPE, v.get("low")
    # --- พขร. ลา/หยุด: คนที่ลาตั้งแต่ตอนโหลดไม่นับเป็นคนขับ / ลาระหว่างเที่ยว = งานต้องจบก่อนวันลา เกินได้ 3 ชม. ---
    off, nd = leave(t, v), v["nd"]
    gone = sum(1 for x in off if x[4])
    if gone and nd > gone:
        nd -= gone
    hit = [0 if x[4] else x[3] for x in off if (x[3] > LEAVE_OK or x[4]) and not (x[4] and v["nd"] > gone)]      # ไม่มีคนขับตั้งแต่แรก = งานยาวสั้นไม่ต่างกัน
    c += C_LEAVE + int(min(max(hit), 48) * C_LEAVE_H) if hit else C_LEAVE_ONE if gone else 0
    for n, s, x, h1, away in off:
        d1, back = f"{n} ลงสถานะ {s} วันที่ {_dth(x)[:-5]}", _fmt(finish(t, v))
        back = f"งานนี้กลับถึงฟลีตประมาณ {back[-5:]} น. ({int(back[8:10])}/{int(back[5:7])})"
        if away and v["nd"] > gone:
            w.append(["warn", f"{d1} ตรงกับวันโหลด จึงเหลือคนขับ {nd} คน", f"พขร. {s} เหลือขับ {nd} คน"])
        elif away or h1 > LEAVE_OK:
            w.append(["bad", f"{d1} " + ("ตรงกับวันโหลด ไม่มีคนขับ" if away else f"แต่{back} กินเข้าไปในวันลา {_hm(h1)} (ให้เกินได้ {LEAVE_OK} ชม.)"), f"พขร. {s}"])
        else:
            c += int(h1 * 1000)
            w.append(["info", f"{d1} {back} เกินเข้าวันลา {_hm(h1)} ยังไม่เกิน {LEAVE_OK} ชม. ที่ยอมได้", ""])
    if sr and b == "far":
        c += C_SR_FAR
        w.append(["warn", f"รถปั๊มศรีราชา ไปสาย{KIND_TH[kind(t['km'])]} (ปกติไปใกล้-กลาง) เพราะรถคันอื่นไม่พอ", "ปั๊มศรีราชาไปไกล"])
    if nd <= 1:
        if b == "far":
            c += FORBID + int((t["km"] - MID_MAX) * C_FAR_KM)
            w.append(["bad", f"ขับ 1 คน แต่เป็นสาย{KIND_TH[kind(t['km'])]} (ให้เปลี่ยนรถ หรือเพิ่มคนขับ)", "ขับ 1 ไปไกล"])
        elif b == "mid":
            # ปั๊มศรีราชาไปใกล้ได้ตลอด จึงให้คันอื่นไปกลางก่อน / ในสายกลางเอาเที่ยวที่กม. น้อยสุด
            # คันที่เพิ่งไปใกล้มา = ถึงคิวไปกลาง
            turn = h and h[-1]["band"] == "near"
            # ปั๊มศรีราชาที่โหลดช้าเมื่อวาน: งานช้ามักเป็นสายกลาง จึงไม่กันไว้ ไม่งั้นจะได้งานใกล้ที่โหลดเร็วแทน
            stay = sr and not low and not (v.get("prev") or {}).get("late")
            c += (C_SINGLE_MID if stay else C_TURN_MID if turn else C_ALT_MID) + int((t["km"] - NEAR_MAX) * C_MID_KM)
            # สลับใกล้-กลางตามปกติ = ไม่ต้องเตือน
            w.append(["info" if turn or low else "warn", f"ขับ 1 คน ไปสายกลาง {t['km']:.0f} กม." + (" (สลับจากสายใกล้)" if turn else ""),
                      "" if turn or low else "ขับ 1 ไปกลาง"])
            if low:
                w.append(["info", f"ปั๊มศรีราชา ขยับไปสายกลาง เพราะ{low}", ""])
        elif not b:
            c += C_SINGLE_MID // 2
        if not v["nd"]:
            w.append(["bad", "รถคันนี้ไม่มีชื่อ พขร.", "ไม่มี พขร."])
            c += C_LATE
    elif b == "near" and not sr:
        c += C_DOUBLE_NEAR
    if v["nd"] and not v["n1"]:
        w.append(["bad", "ช่องคนโหลดว่าง แต่มีชื่อคนที่ 2 (เช็คช่อง พขร.1 / พขร.2)", "คนโหลดว่าง"])
    if v.get("k1") and v.get("k1") == v.get("k2"):
        w.append(["bad", f"ช่อง พขร.1 และ พขร.2 เป็นเลข {v['k1']} เหมือนกัน", "เลข พขร. ซ้ำ"])
    if t["slots"] and v["slots"] != t["slots"]:
        c += C_FIXED
        w.append(["bad", f"งานระบุ {t['slots']} ช่อง แต่รถมี {v['slots'] or '-'} ช่อง", "ช่องไม่ตรง"])
    elif not t["slots"] and v["slots"] and v["slots"] < 8:
        c += C_SLOTS             # เก็บรถช่องน้อยไว้ให้งานที่ระบุช่องก่อน
    # --- เวลาโหลด ---
    tl, vl = _pdt(t["tload"]) if t["tload"] else None, _pdt(v["tload"]) if v["tload"] else None
    at = ready(v, t.get("org"))
    last = [x["band"] for x in h[-2:] if x["band"]]
    again = bool(b and last and last[-1] == b and not (b == "near" and sr and not low))
    pump = reach(t, v, nd) if tl and t["km"] else None
    due = "" if not pump or not pump["tp"] else f"คาดว่าถึงปั๊มแรก {_fmt(pump['at'])[-5:]} น. ({pump['at'].day}/{pump['at'].month}) กำหนด {_fmt(pump['tp'])[-5:]} น. ({pump['tp'].day}/{pump['tp'].month}) " + (
        f"ช้า {_hm(pump['over'])}" if pump["over"] * 60 >= 1 else f"ทัน เผื่อ {_hm(max(0, -pump['over']))}")
    if tl and at and _hours(tl, at) * 60 > LATE_OK:
        late = _hours(tl, at)
        c += C_LATE + int(min(late, 48) * C_LATE_H)      # ช้ามากแย่กว่าช้านิดเดียว: รถที่ช้าอยู่แล้วให้ไปเที่ยวที่ช้าน้อยสุด
        home = "รถจอดอยู่ฟลีต" if v["pos"]["km"] <= HOME_KM and not v.get("wait") else f"รถน่าจะกลับถึงฟลีต {_fmt(v['back'])[-5:]} น. ({v['back'].day}/{v['back'].month})" + _rest(v["pos"])
        w.append(["bad", f"ไม่ทันเวลาโหลด: {home} ถึงจุดโหลด {_fmt(at)[-5:]} น. ช้าไป {_hm(late)}" + (f" · {due}" if due else ""), "ไม่ทันโหลด"])
    elif tl and at and (v["pos"]["km"] > 15 or v.get("wait")) and _hours(at, tl) < TIGHT_H:
        # Got 2026-12-28: เหลือไม่ถึง 1 ชม. ให้ดูว่ารอบก่อนเป็นคนเดียวกันไหม "ถ้าขับ 2 คนไม่ติด" / ไม่ถึง 30 นาที เตือนทุกคัน เพราะตัวรถเองอาจมาไม่ทัน
        p, near = v.get("before") or {}, _hours(at, tl) < .5
        x = f"น่าจะถึงฟลีต {_fmt(v['back'])[-5:]} น. ถึงจุดโหลด {_fmt(at)[-5:]} น. " + (f"ก่อนโหลดแค่ {_hm(_hours(at, tl))}" if at <= tl else f"ช้ากว่าเวลาโหลด {_hm(_hours(tl, at))}")
        who = "" if v["nd"] != 1 else f" · รอบก่อน ({p['job']}) คนเดียวกันขับ" if p.get("same") else f" · รอบก่อน ({p['job']}) คนอื่นขับ" if p.get("same") is False else " · ไม่มีชื่อ พขร. รอบก่อน จึงไม่รู้ว่าคนเดียวกันไหม"
        warn = near or v["nd"] == 1 and p.get("same") is not False
        c += (C_NEAR if near else 0) + (C_SAME if warn and v["nd"] == 1 else 0)
        w.append(["warn", "เฉียดเวลา " + x + who + (f" · {due}" if due else ""), "เฉียดเวลา"] if warn else ["info", x + (who or " · ขับ 2 คน สลับกันขับได้"), ""])
    elif tl and haspos and not at:
        c += C_BLIND                             # ไม่มีพิกัด: ไม่รู้ว่ากลับทันไหม
    if again and tl and at and at <= tl:
        # จำเป็นต้องซ้ำสาย: รถที่ถึงเร็วให้งานโหลดเร็ว (Got 2026-12-26) ไม่คิดโทษที่ย้ายมาเร็วกว่าเวลาที่ตั้ง
        c += int(min(_hours(at, tl), 48) ** 2 * C_WAIT)
    elif tl and vl and tl < vl:
        e = _hours(tl, vl)
        # เลื่อนเกิน 8 ชม. คิดสองเท่า = เอาคันที่เวลาใกล้เคียงก่อน แล้วค่อยดูคันที่อยู่ใกล้ฟลีตกว่า
        c += C_EARLY + int((e + max(0, e - 8)) * C_EARLY_H)
        if v.get("back"):
            c += int(min(v["pos"]["km"], 600) * C_AWAY_KM)
        else:
            c += C_NOGPS if not haspos else C_LATE // 2
    elif tl and vl and tl > vl:
        c += int(_hours(vl, tl) * C_LATER_H)
    # --- โหลดช้าเมื่อวาน -> วันนี้โหลดช้า ---
    oc, ow = order(t, v)
    c, w = c + oc, w + ow
    # --- ถึงปั๊มทันเวลาในไฟล์ไหม (ขับ 1 คน รวมพักตามรอบ) ---
    if pump:
        slow, rest = (pump["over"] or 0) * 60 > LATE_OK, pump["need"] - pump["h"]
        x = due if nd != 1 else f"ขับ 1 คน: ขับ {_hm(pump['h'])} รวมพัก {_hm(pump['need'])}" + (
            f" (ก่อนโหลดได้พัก {_hm(max(0, _hours(pump['free'], tl)))} เที่ยวก่อนขับมาแล้ว {_hm(pump['used'])} ในรอบ" + (
                f" · พักสะสม {_hm(pump['had'])} จึงพักเพิ่มแค่ที่ขาด {_hm(DRIVE_STOPS[-1][1] - pump['had'])}" if pump["had"] and not pump["left"] else "") + ")" if pump["used"] else "") + (f" {due}" if due else "")
        # ช้าเพราะต้องพัก / งานที่ไฟล์ไม่มีเวลาถึงปั๊ม: เตือนถ้าต้องหยุดพักยาว 10 ชม. ก่อนถึง
        if slow and (pump["over"] - rest) * 60 <= LATE_OK or not pump["tp"] and rest >= DRIVE_STOPS[-1][1]:
            c += C_REST + int(min(max(0, 10 if pump["over"] is None else pump["over"] - 1), 8) * C_REST_H)      # ไม่เกินโทษปั๊มศรีราชาไปกลาง (C_SINGLE_MID)
            w.append(["warn", x + ("" if pump["tp"] else " ต้องพัก 10 ชม. ก่อนถึงปั๊ม"), "พักไม่พอ"])
        elif slow:                               # รถมาโหลดช้าจนส่งไม่ทันด้วย = หนักกว่ารถที่ช้าแต่ยังส่งทัน / รถมาทันแต่ยังช้า = เวลาในไฟล์ให้น้อยไป
            c += C_PUMP + int(min(pump["over"], 48) * C_PUMP_H)
            w.append(["bad" if at and at > tl else "warn", x + ("" if at and at > tl else " เวลาในไฟล์ให้น้อยไป แม้รถมาโหลดตรงเวลา"), "ถึงปั๊มช้า"])
        elif x:
            w.append(["info", x, ""])
    # --- ขับ 2 คน พร้อมแล้วไม่ควรจอดรอ ---
    idle = waiting(t, {**v, "tload": ""} if again else v, nd)      # จำเป็นต้องซ้ำสาย = ดูแค่ว่าใครถึงก่อน ไม่ดูเวลาที่ตั้ง
    if idle > PARK_OK:
        c += int((idle - PARK_OK) ** 2 * C_PARK * (EVEN_PARK if even else 1))
        x = f"ขับ 2 คน พร้อมที่จุดโหลดตั้งแต่ {_fmt(at)[-5:]} น. ({at.day}/{at.month}) ต้องจอดรอถึงเวลาโหลด {_hm(_hours(at, tl))}"
        w.append(["warn", x, f"จอดรอ {_hours(at, tl):.0f} ชม."] if idle > PARK_TAG else ["info", x, ""])
    # --- ไม่ให้สายซ้ำ --- (ไกล / ไกลมาก = คนละสาย Got 2026-12-26 "พยายามสลับกัน อย่าให้ซ้ำสายเดิม ถ้าไม่จำเป็น")
    k, kinds = kind(t["km"]), [kind(x["km"]) for x in h[-2:] if x["band"]]
    if b == "far" and last and last[-1] == b and kinds[-1] != k:
        run = 2 if len(last) > 1 and last[0] == b else 1
        c += C_LONG3 if run == 2 else C_LONG2
        w.append(["warn", f"วิ่งไกล/ไกลมาก ติดกัน {run + 1} รอบ", f"วิ่งยาว {run + 1} รอบติด"] if run == 2 else
                 ["info", f"สลับจากสาย{KIND_TH[kinds[-1]]}เป็นสาย{KIND_TH[k]}", ""])
    elif b and last and last[-1] == b:
        run = 2 if len(last) > 1 and kinds[0] == k else 1
        if b == "mid":
            c += C_REPEAT if nd <= 1 else C_MIDMID * run
            if nd <= 1 and not low:
                w.append(["warn", f"ขับ 1 คน สายกลางซ้ำติดกัน {run + 1} รอบ", f"กลางซ้ำ {run + 1} รอบ"])
        elif b == "near" and sr and not low:
            a = h[-1]["km"]
            c += int(C_SR_VARY * (1 - min(abs(t["km"] - a), 120) / 120))
            w.append(["info", f"ปั๊มศรีราชา ไปใกล้ต่อได้ · เที่ยวก่อน {a:.0f} กม. → เที่ยวนี้ {t['km']:.0f} กม.", ""])
        else:
            # ไกล → ไกลมาก → ไกลมาก ก็วิ่งยาว 3 รอบติดด้วย: ต้องแย่กว่า ไกล → ไกลมาก → ไกล ไม่ใช่ดีกว่า
            c += (C_REPEAT3 if run == 2 else C_REPEAT) + (C_LONG3 if b == "far" and len(last) > 1 and last[0] == b and run == 1 else 0)
            w.append(["warn", f"สาย{KIND_TH[k]}ซ้ำติดกัน {run + 1} รอบ", f"{KIND_TH[k]}ซ้ำ {run + 1} รอบ"])
    # --- ไกล/ไกลมาก: กระจายให้ได้ไปทุกคัน ---
    if nd > 1:
        c += queue(t, v, even)
        for x, name in (("share", "ไกลมาก"), ("long", "ไกล+ไกลมาก")):
            if v.get(x) and (k == "xfar" or b == "far" and x == "long"):
                w.append(["info", f"{name} {SHARE_DAYS} วันล่าสุด คันนี้ไป {v[x][0]:g} เที่ยว · รถขับ 2 คนที่ได้น้อยสุด {v[x][1]:g} เที่ยว", ""])
    # --- กม. สะสมเดือนนี้: คันที่วิ่งน้อยได้สายยาวก่อน ---
    if t["km"]:
        c += int(v["rank"] * min(t["km"], 900))
    else:
        c += C_UNKNOWN
        w.append(["warn", "ไม่รู้ กม. ของเที่ยวนี้ (พิมพ์ กม. ขาเดียวในช่องได้)", "ไม่รู้ กม."])
    return c, w


def _hm(hours):
    m = round(hours * 60)
    return f"{m // 60}:{m % 60:02d} ชม."


def continuous(days, d):
    """วันที่มีเที่ยว -> True ถ้าช่วงก่อนวันที่จัดวิ่งต่อเนื่อง (ไม่ใช่จอดหายไปนานแล้วเพิ่งกลับมา)"""
    end = datetime.strptime(d, "%Y-%m-%d")
    ago = sorted({(end - datetime.strptime(x, "%Y-%m-%d")).days for x in days})
    ago = [x for x in ago if 1 <= x <= RUN_DAYS]
    marks = [0, *ago, RUN_DAYS + 1]
    return len(ago) >= RUN_MIN and max(b - a - 1 for a, b in zip(marks, marks[1:])) <= RUN_GAP


def low_sr(hist, vtype, d):
    """{เบอร์รถปั๊มศรีราชาที่กม. น้อยไปทั้งที่วิ่งต่อเนื่อง: เหตุผล} เทียบค่ากลางของคันที่วิ่งต่อเนื่องในกลุ่ม"""
    km = {}
    for v, h in hist.items():
        if vtype.get(v) == SR_TYPE and continuous([x["d"] for x in h], d):
            km[v] = sum(x["km"] for x in h if x["d"][:7] == d[:7]) * 2
    if len(km) < 3:
        return {}
    med = median(km.values())
    few = sorted(km, key=km.get)[:max(1, len(km) // 4)]
    return {v: f"กม. เดือนนี้ {k:,.0f} น้อยกว่าค่ากลางของกลุ่ม ({med:,.0f}) ทั้งที่วิ่งต่อเนื่อง" for v, k in km.items() if v in few and k < med * LOW_KM}


def move_reason(t, v, todo, pool):
    """เวลาที่ทีมตั้งรถไว้ -> เวลาโหลดของงานที่ได้ + เหตุผล / เวลาโหลดของปลายทางไม่เปลี่ยน มีแต่รถที่ย้าย (Got 2026-12-24 "บอกด้วยว่าเวลาเดิมตั้งเท่าไร ย้ายไปเป็นเวลานี้ เพราะอะไร")"""
    if not t["tload"] or not v["tload"] or t["tload"] == v["tload"]:
        return None
    a, b = _pdt(v["tload"]), _pdt(t["tload"])
    hm = lambda x: _fmt(x)[-5:] + ("" if a.date() == b.date() else f" ({x.day}/{x.month})")  # noqa: E731
    last, tk = kind(v["hist"][-1]["km"]) if v["hist"] else "", kind(t["km"])
    same = [x for x in todo if x["tload"] == v["tload"]]
    set_ = sum(1 for x in pool if x["tload"] == v["tload"])
    sr = v["vtype"] == SR_TYPE and not v["low"]
    far = [x for x in same if x["band"] == "far"]
    again = [x for x in same if last and last != "mid" and kind(x["km"]) == last and not (sr and last == "near")]
    why = []
    at = ready(v, t["org"])
    if at and at > a:
        why.append(f"ไม่ทัน {hm(a)} (น่าจะถึงจุดโหลด {_fmt(at)[-5:]})")
    elif not same:
        why.append(f"ไม่มีงานโหลด {hm(a)}")
    elif v["nd"] <= 1 and t["band"] != "far" and len(far) == len(same):
        why.append(f"งาน {hm(a)} เป็นสายไกลทั้ง {len(same)} เที่ยว ขับ 1 คนไปไม่ได้")
    elif again and len(again) == len(same):
        why.append(f"งาน {hm(a)} เป็นสาย{KIND_TH[last]}ทั้ง {len(same)} เที่ยว ซึ่งคันนี้เพิ่งไปมา")
    elif set_ > len(same):
        why.append(f"{hm(a)} ตั้งรถไว้ {set_} คัน แต่มีงาน {len(same)} เที่ยว")
    else:
        why.append(f"งาน {hm(a)} ให้คันที่เหมาะกว่าไปแล้ว")
    n, m = sum(1 for x in todo if x["tload"] == t["tload"]), sum(1 for x in pool if x["tload"] == t["tload"])
    if n > m:
        why.append(f"{hm(b)} มีงาน {n} เที่ยว แต่ตั้งรถไว้ {m} คัน")
    if last and tk and last != tk:
        why.append(f"ได้สลับจากสาย{KIND_TH[last]}เป็นสาย{KIND_TH[tk]}")
    early = b < a
    if early and last and last == tk and at and at <= b and not (sr and last == "near"):
        why.append("จำเป็นต้องซ้ำสาย รถถึงเร็วจึงให้งานโหลดเร็ว")
    if early:
        p = v["pos"]
        why.append("ยังไม่รู้ว่ารถกลับทันไหม" if not v["back"] else f"จบ{p['out']}แล้วน่าจะกลับถึงฟลีต {_fmt(v['back'])[-5:]}" + (" ทันโหลด" if at <= b else "") if p.get("jobs") else "รถอยู่ที่ฟลีตแล้ว" if p["km"] <= 2 else
                   f"รถห่างฟลีต {p['km']} กม. น่าจะถึง {_fmt(v['back'])[-5:]}" + (" ทันโหลด" if at <= b else ""))
    return {"vno": v["vno"], "row": t["row"], "from": v["tload"], "to": t["tload"], "early": early, "why": " · ".join(why)}


def problems(t, v, haspos):
    """ปัญหาของคู่นี้ที่แก้ได้ด้วยการเปลี่ยนรถ -> [(ความหนัก, ข้อความ)]"""
    out, w = [], pair(t, v, haspos)[1]
    for _, text, tag in w:
        if tag == "พักไม่พอ" and any(x[2] == "ขับ 1 ไปไกล" for x in w):      # ไปไกลคนเดียว = ปัญหาเดียวกัน ไม่นับซ้ำ
            continue
        c = next((c for rx, c in FIXABLE if rx.search(tag)), 0)
        if c:
            out.append((c, "ขับ 1 คน ไปสายไกลไม่ได้" if tag.startswith("ขับ 1 ไปไกล") else text))
    return out


def groups(old, cur):
    """เที่ยวที่รถเปลี่ยน จับกลุ่มที่สลับกันเอง -> [[แถว, ...]] คืนของเดิมต้องคืนทั้งกลุ่ม ไม่งั้นรถซ้ำ"""
    rows = [r for r in {**old, **cur} if old.get(r, "") != cur.get(r, "")]
    at, out, seen = {}, [], set()
    for r in rows:
        for v in {old.get(r, ""), cur.get(r, "")} - {""}:
            at.setdefault(v, []).append(r)
    for r in rows:
        if r in seen:
            continue
        g, stack = [], [r]
        while stack:
            x = stack.pop()
            if x in seen:
                continue
            seen.add(x)
            g.append(x)
            stack += [y for v in {old.get(x, ""), cur.get(x, "")} - {""} for y in at[v]]
        out.append(sorted(g))
    return out


def loaded(d, mine, h):
    """งานที่โหลดในวันก่อนวันที่จัด -> {set: เวลาตั้งโหลด, act: เวลาเข้าโรงจ่ายจริง, rnd, day, late: รอบ 2 หรือโหลดเย็น} / ไม่มีงานวันก่อน = None
    mine = เที่ยวในชีตรายงาน, h = ประวัติรวมไฟล์ KM (KM มีแต่เวลาออก จึงใช้เป็นเวลาจริงเท่านั้น)"""
    if any(x["load"][:10] >= d for x in mine):   # มีงานรอบก่อนของวันนี้แล้ว = ต่อจากเที่ยวนั้น ไม่ใช่เมื่อวาน
        return None
    y = (datetime.strptime(d, "%Y-%m-%d") - timedelta(days=1)).strftime("%Y-%m-%d")
    x = max((x for x in mine if x["load"][:10] == y), key=lambda x: x["load"], default=None)
    act = (x["enter"] or x["out"]) if x else max((f"{x['d']} {x['t']}" for x in h if x["d"] == y and x["t"]), default="")
    if not x:
        return {"set": "", "act": act, "rnd": "", "day": y, "late": False} if act else None
    return {"set": x["load"], "act": act, "rnd": x["rnd"], "day": x["day"], "late": x["rnd"] == "2" or int(x["load"][11:13]) >= EVENING}


def order(t, v):
    """วันนี้ไม่ควรโหลดเร็วกว่าเวลาที่โหลดเมื่อวาน (ถ้าเมื่อวานช้ากว่าทุกงานวันนี้ = ได้งานช้าสุด) -> (คะแนน, เหตุผล)"""
    p, tl = v.get("prev"), _pdt(t["tload"]) if t["tload"] else None
    if not p or not tl:
        return 0, []
    top, c, w = _pdt(t.get("last") or t["tload"]), 0, []
    short = lambda x: max(0, _hours(tl, min(_pdt(x) + timedelta(days=1), top)))  # noqa: E731
    if p["set"]:
        a, z, n = p["set"][-5:], t["tload"][-5:], short(p["set"])
        x = f"งาน {_dth(p['day'])[:5]}" + (f" รอบ {p['rnd']}" if p["rnd"] else "") + f" ตั้งโหลด {a}" + (f" เข้าจริง {p['act'][-5:]}" if p["act"] else "")
        if n:
            c += C_ORDER + int(n * C_ORDER_H) if p["late"] else C_ORDER2 + int(n * C_ORDER2_H)
            w.append(["warn", f"{x} แต่เที่ยวนี้โหลด {z} เร็วไป (รถที่โหลดช้าเมื่อวาน ควรได้งานโหลดช้า)", f"เมื่อวานโหลด {a}" + (" ได้งานเร็ว" if p["late"] else "")])
        else:
            w.append(["info", f"{x} → เที่ยวนี้โหลด {z}", ""])
    if p["act"] and p["act"] > p["set"]:         # เข้าโหลดจริงช้ากว่าที่ตั้ง: เอางานช้าก่อน ถ้าเลือกได้
        c += int(max(0, short(p["act"]) - (short(p["set"]) if p["set"] else 0)) * C_ACT_H)
    return c, w


def late_h(t, v):
    """ช้ากว่าเวลาโหลดกี่ ชม. (ทันหรือไม่รู้ = 0)"""
    tl, at = _pdt(t["tload"]) if t["tload"] else None, ready(v, t.get("org"))
    h = _hours(tl, at) if tl and at else 0
    return h if h * 60 > LATE_OK else 0


def arrange(todo, pool, haspos, first=None):
    """จัดเที่ยวที่ว่างด้วยรถข้างล่าง + แก้เที่ยวที่ใส่รถมาแล้วเฉพาะที่ผิดกฎ -> {แถว: เบอร์รถ}
    แก้โดยสลับทีละคู่ (หรือเอารถข้างล่างที่เหลือมาแทน) คนอ่านจึงตามได้ว่าใครสลับกับใคร และคืนของเดิมทีละคู่ได้
    first (dict ว่าง) = รับรถก่อนสลับของทุกเที่ยว ใช้ตอนกดคืนของเดิม"""
    by = {v["vno"]: v for v in pool}
    empty, free = [t for t in todo if not t["vno"]], [v for v in pool if not v.get("trip")]
    dummy = [FORBID * 3] * len(empty)            # ใส่รถให้ครบก่อนแล้วค่อยเตือน (Got 2026-12-26) ว่างเฉพาะตอนรถไม่พอ
    got = {t["row"]: free[j]["vno"] for t, j in zip(empty, assign_min([[pair(t, v, haspos)[0] for v in free] + dummy for t in empty]))
           if j is not None and j < len(free)}
    got |= {t["row"]: t["vno"] for t in todo if t["vno"]}
    # สลับได้ทั้งเที่ยวที่ไฟล์ใส่รถมาแล้วและเที่ยวที่เพิ่งจัดให้: ไฟล์จริงใส่มาบางเที่ยว รถขับ 2 คนอาจอยู่ในกลุ่มที่เพิ่งจัด
    had, old = [t for t in todo if t["row"] in got], dict(got)
    if first is not None:
        first.update(old)
    spare = [v for v in free if v["vno"] not in got.values()]
    bad = {t["row"]: sum(c for c, _ in problems(t, by[old[t["row"]]], haspos)) for t in had}
    was = {t["row"]: late_h(t, by[old[t["row"]]]) for t in had}

    def cost(t, v, change=C_CHANGE):
        return pair(t, v, haspos)[0] + (change if t["vno"] else change // 10) + (C_HASREF if v.get("today") and v.get("trip") else 0)
    # 1) เรื่องหนัก (ขับ 1 ไปไกล / ไม่ทันโหลด / ช่องไม่ตรง / โหลดเย็นเมื่อวานแต่ได้งานเร็ว) คิดพร้อมกันทุกเที่ยว: อยู่ที่เดิม = น้ำหนักปัญหาเดิม / ย้าย = คะแนนคู่ใหม่ + ค่าเปลี่ยนรถ
    #    สลับทีละคู่ไม่พอ เพราะคู่แรกแย่งรถที่อีกเที่ยวจำเป็นต้องใช้
    #    รถที่กลับไม่ทันโหลด = งานนั้นไปไม่ได้จริง: ย้ายได้เมื่อไม่ช้ากว่าที่เที่ยวนั้น หรือรถคันนั้น ช้าอยู่แล้ว
    hard = {r: c + int(min(was[r], 48) * C_LATE_H) if c >= C_ORDER else 0 for r, c in bad.items()}
    if any(hard.values()):
        at = [(old[t["row"]], was[t["row"]]) for t in had] + [(v["vno"], 0) for v in spare]
        got |= {t["row"]: at[j][0] for t, j in zip(had, assign_min([
            [hard[t["row"]] if x == old[t["row"]] else cost(t, by[x], C_MOVE) if late_h(t, by[x]) <= max(was[t["row"]], h) else FORBID * 9 for x, h in at] for t in had]))}
    # 2) เรื่องรอง (ซ้ำสาย / พักไม่พอ) ของเที่ยวในไฟล์: สลับทีละคู่ เฉพาะเที่ยวที่ข้อ 1 ไม่ได้แตะ
    left = [t for t in had if t["vno"] and got[t["row"]] == old[t["row"]]]
    spare, plans, used = [v for v in spare if v["vno"] not in got.values()], [], set()
    for i, t in enumerate(left):
        r, v = t["row"], by[old[t["row"]]]
        if bad[r]:
            plans += [(bad[r] - cost(t, x), r, x["vno"], None) for x in spare if late_h(t, x) <= was[r]]
        for u in left[i + 1:]:
            q, x = u["row"], by[old[u["row"]]]
            if (bad[r] or bad[q]) and max(late_h(t, x), late_h(u, v)) <= max(was[r], was[q]):
                plans.append((bad[r] + bad[q] - cost(t, x) - cost(u, v), r, x["vno"], q))
    for gain, r, x, q in sorted(plans, key=lambda p: (-p[0], p[1], p[3] or 0)):
        if gain <= 0:
            break
        if not used & {r, x, q} - {None}:
            used |= {r, x, q} - {None}
            got[r] = x
            if q:
                got[q] = old[r]
    return got


class Review:
    """ตรวจซ้ำหลังจัดเสร็จ (Got 2026-12-28 "ช้าหน่อยไม่เป็นไร แค่ต้องการให้เช็คอย่างละเอียด"): ลองสลับทุกเที่ยวกับรถทุกคันบนผลสุดท้าย"""
    WHY = (("^ไม่ทันโหลด", "กลับไม่ทันโหลด"), ("^ขับ 1 ไปไกล", "ขับ 1 คนไปไกลไม่ได้"), ("^ช่องไม่ตรง", "ช่องไม่ตรง"), ("^เมื่อวานโหลด", "เมื่อวานโหลดช้า ต้องได้งานช้า"), (r"^พขร\. ", "พขร. ลา"),
           (r"ซ้ำ \d+ รอบ$", "สายซ้ำ"), ("^พักไม่พอ", "คนขับพักไม่พอ"), ("^ถึงปั๊มช้า", "ถึงปั๊มไม่ทัน"))

    def __init__(self, todo, pool, got, haspos):
        self.by, self.got, self.haspos, self.memo = {v["vno"]: v for v in pool}, got, haspos, {}
        self.held = {}                           # แถว: รถที่ได้เที่ยวนี้ก่อน fair() เปลี่ยน
        self.todo = [t for t in todo if got.get(t["row"]) in self.by]
        self.free = [v["vno"] for v in pool if v["vno"] not in got.values()]

    def at(self, t, x):
        """(คะแนน, น้ำหนักปัญหาที่เปลี่ยนรถแก้ได้, ช้ากี่ ชม., ปัญหา) ของเที่ยว t กับรถ x"""
        k = (t["row"], x)
        if k not in self.memo:
            v, late = self.by[x], late_h(t, self.by[x])
            p = problems(t, v, self.haspos)
            self.memo[k] = (pair(t, v, self.haspos)[0] + (C_CHANGE if t["vno"] and t["vno"] != x else 0) + (C_HASREF if v.get("today") and v.get("trip") not in (None, t["row"]) else 0),
                            sum(c for c, _ in p) + min(late, 48) * C_LATE_H, late, p)
        return self.memo[k]

    def swap(self, t, u=None, x=None):
        """ผลของการสลับรถกับเที่ยว u (หรือเอารถว่าง x มาแทน) -> (คะแนนที่ดีขึ้น, ปัญหาที่ลดลง, มีเที่ยวช้าขึ้นไหม)"""
        a = self.got[t["row"]]
        now, new = [self.at(t, a)], [self.at(t, x or self.got[u["row"]])]
        if u:
            now.append(self.at(u, self.got[u["row"]]))
            new.append(self.at(u, a))
        return sum(n[0] for n in now) - sum(n[0] for n in new), sum(n[1] for n in now) - sum(n[1] for n in new), max(n[2] for n in new) > max(n[2] for n in now)

    def settle(self, limit=60):
        """สลับต่อจนไม่มีคู่ไหนทำให้ดีขึ้นอีก: ต้องลดปัญหาจริง คะแนนรวมดีขึ้น และไม่มีเที่ยวช้าขึ้น -> จำนวนครั้งที่สลับ"""
        for n in range(limit):
            best = None
            for i, t in enumerate(self.todo):
                hurt = self.at(t, self.got[t["row"]])[1]
                for u, x in [*((u, None) for u in self.todo[i + 1:]), *((None, x) for x in self.free if hurt)]:
                    if not hurt and not self.at(u, self.got[u["row"]])[1]:
                        continue
                    gain, less, later = self.swap(t, u, x)
                    if gain > 0 and less > 0 and not later and (best is None or gain > best[0]):
                        best = (gain, t, u, x)
            if not best:
                return n
            _, t, u, x = best
            a = self.got[t["row"]]
            self.got[t["row"]] = x or self.got[u["row"]]
            if u:
                self.got[u["row"]] = a
            else:
                self.free = [y for y in self.free if y != x] + [a]
        return limit

    def turns(self):
        """คิวไกล/ไกลมากของรถปั๊มขับ 2 คน: เที่ยวไหนควรเปลี่ยนเป็นคันที่จอดต่างกันไม่เกิน PARK_EVEN ชม. -> {แถว: เบอร์รถ}
        จับคู่ใหม่พร้อมกันเฉพาะรถขับ 2 คน กับเที่ยวที่ไฟล์ยังไม่ใส่รถ: คันใหม่ต้องไม่ช้ากว่าเดิม ไม่มีปัญหาหนักขึ้น และไม่มีป้ายเตือนใหม่ รถขับ 1 คนจึงไม่กระทบเลย"""
        two = lambda x: self.by[x]["nd"] > 1 and self.by[x].get("long")  # noqa: E731
        mine = [t for t in self.todo if not t["vno"] and two(self.got[t["row"]])]
        car = [self.got[t["row"]] for t in mine] + [x for x in self.free if two(x)]
        # เทียบกับรถที่ได้เที่ยวนี้ตอนแรกด้วย ไม่งั้นเปลี่ยนต่อกันหลายทอดแล้วห่างเกิน PARK_EVEN
        far = lambda t, a, x: None in (at := [ready(self.by[y], t.get("org")) for y in (x, a, self.held.get(t["row"], a))]) or max(abs(_hours(at[0], y)) for y in at) > PARK_EVEN  # noqa: E731
        both = {(t["row"], x): pair(t, self.by[x], self.haspos, True) for t in mine for x in car}
        tags = lambda t, x: {re.sub(r"\d+", "", w[2]) for w in both[t["row"], x][1] if w[2] and w[0] != "info"}  # noqa: E731

        def cost(t, x):
            a, c = self.got[t["row"]], both[t["row"], x][0]
            if x == a:
                return c
            now, new = self.at(t, a), self.at(t, x)
            return FORBID if far(t, a, x) or new[1] > now[1] or new[2] > now[2] or tags(t, x) - tags(t, a) or waiting(t, self.by[x]) > max(PARK_TAG, waiting(t, self.by[a])) else c + C_SWAP
        return {t["row"]: car[j] for t, j in zip(mine, assign_min([[cost(t, x) for x in car] for t in mine])) if car[j] != self.got[t["row"]]} if mine else {}

    def fair(self, limit=20):
        """เปลี่ยนรถตาม turns() จนไม่มีคันไหนควรเปลี่ยนอีก -> {แถว: (รถ, เหตุผล)}"""
        out = {}
        for _ in range(limit):
            new = self.turns()
            if not new:
                break
            for t in self.todo:
                if t["row"] in new and t["band"] == "far":
                    a, x = self.by[self.got[t["row"]]], self.by[new[t["row"]]]
                    say = lambda v: f"ไป {v['long'][0]:g} เที่ยว" + (f" เที่ยวก่อน {v['hist'][-1]['km']:.0f} กม." if v["hist"] else "")  # noqa: E731
                    out[t["row"]] = (x["vno"], f"รถ {x['vno']} กับรถ {a['vno']} จอดต่างกันแค่ {_hm(abs(_hours(ready(a, t.get('org')), ready(x, t.get('org')))))} จึงดูงานไกล/ไกลมากด้วย: {SHARE_DAYS} วันล่าสุด คันนี้{say(x)} · รถ {a['vno']} {say(a)}")
            self.held = {r: self.got[r] for r in new} | self.held
            self.got |= new
            self.free = [x for x in self.by if x not in self.got.values()]
        return out

    def rescue(self):
        """งานไกลที่ได้รถซึ่งกลับช้าจนส่งปั๊มไม่ทัน: ให้คันที่พร้อมไปแทน แม้เป็นปั๊มศรีราชาหรือขับ 1 คน (Got 2026-12-28 เลือก "คันที่พร้อม") -> {แถว: เหตุผล}
        เฉพาะเมื่อคันนั้นถึงปั๊มก่อนอย่างน้อย RESCUE_H ชม. และรถที่ช้าไปทำงานของคันนั้นแล้วยังส่งทัน ไม่งั้นแค่ย้ายความช้าไปอีกเที่ยว"""
        out = {}
        miss = lambda t, x: (reach(t, self.by[x])["over"] or 0) * 60 > LATE_OK  # noqa: E731
        heavy = lambda t, x: {w[2] for w in pair(t, self.by[x], self.haspos)[1] if w[0] == "bad" and re.search("^ช่องไม่ตรง|^พขร|^ไม่มี พขร", w[2])}  # noqa: E731
        for t in sorted((t for t in self.todo if t["band"] == "far"), key=lambda t: (t["tload"], t["row"])):
            a, best = self.got[t["row"]], None
            if not self.at(t, a)[2] or not miss(t, a):
                continue
            was = reach(t, self.by[a])
            for u, x in [*((u, self.got[u["row"]]) for u in self.todo if u is not t), *((None, x) for x in self.free)]:
                if ready(self.by[x], t.get("org")) is None or self.at(t, x)[2] or _hours(reach(t, self.by[x])["at"], was["at"]) < RESCUE_H or heavy(t, x) - heavy(t, a):
                    continue
                if u and (miss(u, a) or reach(u, self.by[a])["tp"] is None and self.at(u, a)[2] or heavy(u, a) - heavy(u, x)):
                    continue
                c = self.at(t, x)[0] + (self.at(u, a)[0] - self.at(u, x)[0] if u else 0)
                if best is None or c < best[0]:
                    best = (c, u, x)
            if best:
                _, u, x = best
                self.got[t["row"]] = x
                if u:
                    self.got[u["row"]] = a
                else:
                    self.free = [y for y in self.free if y != x] + [a]
                now = reach(t, self.by[x])["at"]
                out[t["row"]] = (x, f"ใช้แทนรถ {a} ที่กลับช้าจนส่งปั๊มไม่ทัน: รถ {a} จะถึงปั๊ม {_fmt(was['at'])[-5:]} น. ({was['at'].day}/{was['at'].month}) คันนี้ถึง {_fmt(now)[-5:]} น. ({now.day}/{now.month}) กำหนด {t['tpump'][-5:]} น.")
        return out

    def tried(self, t):
        """เที่ยวที่ยังมีป้าย: ลองรถทุกคันแล้วเป็นอย่างไร -> ข้อความ / ไม่มีปัญหาที่เปลี่ยนรถแก้ได้ = ว่าง"""
        if self.got.get(t["row"]) not in self.by or not self.at(t, self.got[t["row"]])[1]:
            return ""
        why, ok, n = Counter(), [], 0
        for u, x in [*((u, self.got[u["row"]]) for u in self.todo if u is not t), *((None, x) for x in self.free)]:
            n += 1
            gain, less, later = self.swap(t, u, None if u else x)
            if less > 0 and not later:
                ok.append((-less, -gain, x, u))
                continue
            top = max(self.at(t, x)[3], default=None)
            tags = [w[2] for w in pair(t, self.by[x], self.haspos)[1] if top and w[2]]
            why[next((b for a, b in self.WHY if any(re.search(a, y) for y in tags)), "สลับแล้วอีกเที่ยวผิดกฎแทน" if u else "ไม่ดีกว่าเดิม")] += 1
        if ok:
            better = [o for o in ok if o[1] < 0]       # มีได้เฉพาะตอนเลือกรถเอง: ระบบสลับคู่ที่ดีขึ้นให้หมดแล้ว
            _, _, x, u = min(better or ok, key=lambda o: o[:3])
            say = f"รถ {x}" + (f" (สลับกับ {u['depot']} ลำดับ {u['seq']})" if u else " (ยังไม่มีงาน)")
            if better:
                return f"ลองรถอีก {n} คันแล้ว มีคันที่ดีกว่า {len(better)} คัน เช่น {say}"
            a = self.got[t["row"]]
            tags = lambda *p: [w[2] for q, y in p for w in pair(q, self.by[y], self.haspos)[1] if w[2] and w[0] != "info"]  # noqa: E731
            more = Counter(tags((t, x), *([(u, a)] if u else []))) - Counter(tags((t, a), *([(u, x)] if u else [])))
            return f"ลองรถอีก {n} คันแล้ว ที่พอแทนได้มี {len(ok)} คัน เช่น {say} แต่" + (f"จะขึ้นป้าย {', '.join(more)} แทน" if more else "รวมแล้วเสียมากกว่าได้ เช่น เวลาห่างจากที่ตั้งไว้ หรือต้องเปลี่ยนรถในไฟล์เพิ่ม")
        return f"ลองรถอีก {n} คันแล้ว ไม่มีคันที่ดีกว่า: " + " · ".join(f"{k} {c} คัน" for k, c in why.most_common()) if n else ""


def audit(rows, trips, by, chk, pos, sheet, prior, past, due=()):
    """สรุปว่าเช็คอะไรไปบ้าง พบกี่เที่ยว และเรื่องไหนไม่มีข้อมูลให้เช็ค -> [{t: เรื่อง, n: เช็คแล้ว, of: ทั้งหมด, hit: [แถว], miss: ข้อความ}]
    due = เที่ยวไกล/ไกลมากที่มีรถขับ 2 คนจอดใกล้เคียงกันและได้ไปน้อยกว่า (Review.turns)"""
    live = [r for r in rows if r["vno"] in by and (past or not r["gone"])]
    car = [by[r["vno"]] for r in live]
    T = {t["row"]: t for t in trips}
    hit = lambda *p: [r["row"] for r in live if any(x[2].startswith(p) for x in r["w"])]  # noqa: E731
    again = [r["row"] for r in live if any(re.search(r"ซ้ำ \d+ รอบ$|^วิ่งยาว", x[2]) for x in r["w"])]
    names = lambda L: ", ".join(list(dict.fromkeys(L))[:12]) + (f" และอีก {len(set(L)) - 12}" if len(set(L)) > 12 else "")  # noqa: E731
    out = []

    def add(t, n, h, miss="", of=None, say=""):
        out.append({"t": t, "n": n, "of": len(live) if of is None else of, "hit": h, "miss": miss, "say": say})
    empty = [r["row"] for r in rows if not r["vno"]]
    count = Counter(r["vno"] for r in rows if r["vno"])
    add("ได้รถครบ และไม่มีรถซ้ำ 2 เที่ยว", len(rows), empty + [r["row"] for r in rows if count[r["vno"]] > 1], of=len(rows))
    nokm = [r for r in live if any(not p["km"] for p in r["parts"]) and r["how"] != "พิมพ์เอง"]
    add("ระยะทางปลายทาง (ใกล้ กลาง ไกล ไกลมาก)", len(live) - len(nokm), [r["row"] for r in live if not r["km"]],
        f"ไม่รู้ กม. ของ {names([p['name'] for r in nokm for p in r['parts'] if not p['km']])}" if nokm else "")
    add("ขับ 1 คน ไม่ไปสายไกล", len(live), hit("ขับ 1 ไปไกล"))
    nohist = [v["vno"] for v in car if not v["hist"]]
    add("ไม่ซ้ำสายเดิม และไม่วิ่งยาวติดกัน", len(live) - len(nohist), again, f"ไม่มีประวัติเที่ยวของรถ {names(nohist)}" if nohist else "")
    add("จำนวนช่องของรถตรงกับงาน", len(live), hit("ช่องไม่ตรง"))
    nopos = [v["vno"] for v in car if not v["pos"] or v["pos"]["old"]]
    if past:
        add("กลับมาทันเวลาโหลด", 0, [], "งานเลยเวลาโหลดแล้ว พิกัดตอนนี้ใช้เช็คไม่ได้")
    else:
        add("กลับมาทันเวลาโหลด (พิกัด GPS)", len(live) - len(nopos) if pos is not None else 0, hit("ไม่ทันโหลด", "ถึงจุดโหลดช้า", "เฉียดเวลา"),
            "อ่านชีตพิกัดไม่ได้" if pos is None else f"ไม่มีพิกัดหรือพิกัดเก่า รถ {names(nopos)}" if nopos else "")
    if sheet is None:
        add("งานวันก่อนจบหรือยัง และเวลาโหลดเมื่อวาน", 0, [], "อ่านชีตรายงานสถานะรถไม่ได้")
    else:
        none = [v["vno"] for v in car if v["vno"] not in prior]
        add("งานวันก่อนจบหรือยัง", len(live) - len(none), [], f"ไม่มีเที่ยวก่อนหน้าในชีตรายงาน รถ {names(none)} (ดูจากไฟล์ KM และพิกัดแทน)" if none else "",
            say=f"ยังไม่จบ {len(busy)} คัน คิดเวลากลับรวมงานที่เหลือแล้ว" if (busy := hit("ยังไม่จบงาน")) and not past else "")
        y = [v for v in car if v.get("prev") and v["prev"]["set"]]
        add("โหลดช้าเมื่อวาน ได้งานช้าวันนี้", len(y), hit("เมื่อวานโหลด"), of=len(y))
    one = [v for v in car if v["nd"] == 1]
    guess = [v["vno"] for v in one if not _known(v["pos"])]
    add("เวลาพักของรถขับ 1 คน", len(one), hit("พักไม่พอ"), "" if past or not guess else f"ยังไม่มีเวลาพักจริงจาก GPS จึงใช้ค่าประเมิน รถ {names(guess)}", len(one))
    if not past:
        same = Counter({True: "s", False: "o"}.get((v.get("before") or {}).get("same"), "") for v in one)
        add("รถขับ 1 คน รอบก่อนเป็นคนเดียวกันไหม", len(one) - same[""], hit("เฉียดเวลา", "คนขับยังไม่กลับ"),
            f"ไม่มีชื่อ พขร. รอบก่อน รถ {names([v['vno'] for v in one if (v.get('before') or {}).get('same') is None])}" if same[""] else "", len(one),
            f"คนเดียวกัน {same['s']} คัน คนละคน {same['o']} คัน")
        wait = [(waiting(T[r["row"]], v), v["vno"]) for v, r in zip(car, live) if v["nd"] > 1 and v.get("back")]
        two = sum(1 for v in car if v["nd"] > 1)
        add("รถขับ 2 คน ไม่จอดรอนาน", len(wait), hit("จอดรอ"), f"ไม่มีพิกัด {two - len(wait)} คัน" if two > len(wait) else "", two,
            f"รอนานสุด {_hm(max(wait)[0])} (รถ {max(wait)[1]})" if wait and max(wait)[0] else "")
        long = [(T[r["row"]], v) for v, r in zip(car, live) if v.get("long") and T[r["row"]]["band"] == "far"]
        file, n = sum(1 for t, _ in long if t["vno"]), sorted((v["long"][0], v["vno"]) for v in by.values() if v.get("long") and not v.get("away"))
        add("งานไกล/ไกลมาก กระจายให้รถขับ 2 คน", len(long) - file, [t["row"] for t, _ in long if t["row"] in due], f"ไฟล์ใส่รถมาแล้ว {file} เที่ยว ไม่สลับให้เพราะเรื่องนี้" if file else "", len(long),
            f"{SHARE_DAYS} วันล่าสุดก่อนรอบนี้ ได้ไปน้อยสุด {n[0][0]:g} เที่ยว (รถ {n[0][1]}) มากสุด {n[-1][0]:g} เที่ยว (รถ {n[-1][1]})" if n else "")
    late = [r["row"] for r in rows if any(x[2] in ("เวลาถึงปั๊มผิด", "ถึงปั๊มช้า") for x in r["w"])]
    has = [t for t in trips if t.get("tload") and t.get("tpump")]
    add("ถึงปั๊มทันเวลาในไฟล์", len(has), late, f"ไม่มีเวลาโหลดหรือเวลาถึงปั๊ม {len(trips) - len(has)} เที่ยว" if len(has) < len(trips) else "", len(trips))
    who = [n for v in car for n in (v["n1"], v["n2"]) if n]
    lost = [n for n in who if pkey(n) not in chk.who]
    miss = f"ไม่พบในข้อมูลคน: {names(lost)}" if lost else ""
    noday = [n for n in who if pkey(n) in chk.who and not chk.att.get(chk.who[pkey(n)][0], {}).get(chk.lo)]      # ช่องวันนั้นยังว่าง = ยังไม่รู้ว่าลาไหม
    add("พขร. ลาหรือหยุด", len(who) - len(lost) - len(noday), hit("พขร. "),
        " · ".join(x for x in (miss, f"ยังไม่ได้ลงวันทำงานวันที่ {_dth(chk.lo)[:-5]}: {names(noday)}" if noday else "") if x), len(who))
    add("พขร. คนเดียวกันอยู่ 2 คัน", len(who), hit("คนขับซ้ำ"), of=len(who))
    add("พขร. ทำงานติดกันนานเกินไป", len(who) - len(lost), hit("ทำงาน "), miss, len(who))
    nodate = [n for n in who if pkey(n) in chk.who and not chk.start.get(pkey(n), (None, ""))[0]]
    add(f"พขร. เข้างานครบ {NEW_MONTHS} เดือน", len(who) - len(lost) - len(nodate), hit(NEW_TAG),
        " · ".join(x for x in (miss, f"ยังไม่ได้ลงวันเข้างาน: {names(nodate)}" if nodate else "") if x), len(who))
    top = [(v, T[r["row"]]) for v, r in zip(car, live) if T[r["row"]]["org"] == "TOP SR"]
    blank = [n for v, _ in top for n in (v["n1"], v["n2"]) if n and not _card(chk.who.get(pkey(n), ("", ""))[1])] + [f"รถ {v['vno']}" for v, _ in top if not _card(chk.car.get(v["vno"], ""))]
    add("บัตร TOP ของคนและรถ", len(top) - len({v["vno"] for v, _ in top if f"รถ {v['vno']}" in blank or v["n1"] in blank or v["n2"] in blank}), hit("บัตร TOP"), f"ไม่มีวันหมดอายุในแอป: {names(blank)}" if blank else "", len(top))
    nolog = [v["vno"] for v in car if v["vno"] not in chk.log]
    add("สถานะรถพร้อมใช้", len(live) - len(nolog), hit("รถไม่พร้อม"), f"ไม่มีบันทึกสถานะ 3 วันล่าสุด รถ {names(nolog)}" if nolog else "")
    return out


def changes(trips, got, by, haspos, first=None):
    """รายการ เดิม -> ใหม่ พร้อมเหตุผล (เดิม = เบอร์รถในไฟล์ หรือที่ระบบจัดให้รอบแรก)
    เที่ยวที่ไฟล์ยังว่าง ไม่ลงรายการ (เห็นในตารางอยู่แล้ว) เว้นแต่แก้เอง / first = รถก่อนสลับของเที่ยวพวกนั้น ใช้คืนของเดิมให้ครบทั้งกลุ่ม"""
    T, first = {t["row"]: t for t in trips}, first or {}
    old, cur = {t["row"]: t["vno"] or first.get(t["row"]) or t["old"] for t in trips if not t["fixed"]}, got
    where = {v: r for r, v in got.items()}
    job = lambda r: f"{T[r]['depot']} เที่ยวที่ {T[r]['seq']}".strip()  # noqa: E731
    car = lambda v: {"vno": v, "n": [x for x in (by[v]["n1"], by[v]["n2"]) if x]} if v in by else {"vno": v, "n": []}  # noqa: E731
    out = []
    for i, g in enumerate(groups(old, cur)):
        file = any(T[r]["vno"] for r in g)
        bad = {r: [x for c, x in problems(T[r], by[old[r]], haspos) if T[r]["vno"] or c >= C_ORDER] for r in g if old[r] in by and file}
        bad = {r: x for r, x in bad.items() if x}
        for r in g:
            t, n = T[r], cur.get(r, "")
            o = t["vno"] or t["old"]             # เที่ยวที่ไฟล์ว่าง: "เดิม" = คันที่ผู้ใช้เห็นรอบแรก
            if not o or o == n:
                continue
            if t["vno"] and r in bad:
                why = [f"รถ {o} " + " · ".join(bad[r])]
            elif t["vno"] and bad:
                x = [f"รถ {old[k]} ({job(k)})" for k in bad]
                why = ["สลับเพื่อแก้ " + ", ".join(x[:2]) + (f" และอีก {len(x) - 2} เที่ยว" if len(x) > 2 else "")]
            else:
                why = ["แก้เอง"]
            v = by.get(n)
            if v and v["tload"] and t["tload"] and v["tload"] != t["tload"]:
                h = _hours(_pdt(v["tload"]), _pdt(t["tload"]))
                why.append(f"รถ {n} เดิมโหลด {v['tload'][-5:]} มาโหลด {t['tload'][-5:]} ({'ช้าลง' if h > 0 else 'เร็วขึ้น'} {_hm(abs(h))})")
            out.append({"row": r, "g": i, "job": job(r), "raw": t["raw"], "tload": t["tload"], "km": t["km"], "band": t["band"],
                        "old": car(o), "new": car(n), "oldTo": job(where[o]) if o in where else "", "file": bool(t["vno"]), "back": {str(k): old[k] for k in g},
                        "sap": [x for x in {o, n} if x in by and by[x]["today"]], "why": why})
    return out


def parked(days, d, first):
    """ใน 14 วันก่อนวันที่จัด ไม่มีเที่ยวติดกันนานสุดกี่วัน (นับเท่าที่ไฟล์ KM มีข้อมูล ตั้งแต่ first)"""
    end = datetime.strptime(d, "%Y-%m-%d")
    ago = lambda x: (end - datetime.strptime(x, "%Y-%m-%d")).days  # noqa: E731
    marks = [0, *sorted({ago(x) for x in days if 1 <= ago(x) <= RUN_DAYS}), min(RUN_DAYS, ago(first)) + 1]
    return max(b - a - 1 for a, b in zip(marks, marks[1:]))


def _card(v):
    """"31/12/2026" หรือ พ.ศ. -> date / อ่านไม่ได้ = None"""
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", str_(v))
    try:
        return datetime(int(m[3]) - (543 if int(m[3]) > 2400 else 0), int(m[2]), int(m[1])) if m else None
    except ValueError:
        return None


def tenure(start, ref):
    """(เข้างานมาแล้วกี่เดือน, เศษกี่วัน, วันที่ครบ NEW_MONTHS เดือน) ณ วันที่ ref / 31 ต.ค. + 4 เดือน = 28 ก.พ."""
    def add(n):
        y, m = divmod(start.month - 1 + n, 12)
        return datetime(start.year + y, m + 1, min(start.day, monthrange(start.year + y, m + 1)[1]))
    n = max(0, (ref.year - start.year) * 12 + ref.month - start.month)
    n -= n > 0 and add(n) > ref
    return n, max(0, (ref - add(n)).days), add(NEW_MONTHS)


class Checks:
    """แจ้งเตือนจากข้อมูลในแอป (Got 2026-12-26 "แจ้งเตือนก็พอ"): พขร. ลา/หยุด, รถไม่พร้อม, บัตร TOP, ทำงานติดกันกี่วัน, เข้างานไม่ถึง 4 เดือน"""

    def __init__(self, veh, lo, hi):
        names = {pkey(n) for v in veh for n in (v["n1"], v["n2"]) if n}
        cfg = master_cfg("people")[0]
        nm, top = cfg["COL"].get("NAME"), cfg["CARD_FROM"] if cfg["CARD_TO"] >= cfg["CARD_FROM"] else 0
        self.who, self.car, self.att, self.log, self.start = {}, {}, {}, {}, {}
        since, est = cfg["COL"].get("START"), cfg["COL"].get("ESTATUS")
        for r in read_master("people")["rows"] if nm else []:
            k = pkey(r["cells"][nm - 1])
            if k in names:
                self.who[k] = (r["key"], str_(r["cells"][top - 1]) if top else None)
                self.start[k] = (_card(r["cells"][since - 1]) if since else None, str_(r["cells"][est - 1]).strip() if est else "")
        cfg = master_cfg("vehicles")[0]
        vn, top = cfg["COL"].get("VNO"), cfg["CARD_FROM"] if cfg["CARD_TO"] >= cfg["CARD_FROM"] else 0
        for r in read_master("vehicles")["rows"] if vn and top else []:
            self.car[_vno(r["cells"][vn - 1])] = str_(r["cells"][top - 1])
        day = lambda x, n: (datetime.strptime(x, "%Y-%m-%d") + timedelta(days=n)).strftime("%Y-%m-%d")  # noqa: E731
        for r in db.query("select date, key, status from attendance where key = any(%s) and date between %s and %s",
                          ([k for k, _ in self.who.values()], day(lo, -90), hi)):
            self.att.setdefault(r["key"], {})[r["date"]] = str_(r["status"])
        for r in db.query("select key, date, status, tstatus from vehicle_log where date between %s and %s order by date", (day(lo, -3), lo)):
            self.log[_vno(r["key"])] = r
        self.day, self.lo = day, lo

    def off(self, v):
        """วันที่ พขร. ของรถนี้ไม่ได้ทำงาน ตั้งแต่วันที่จัด -> [(ชื่อ, {วัน: สถานะ})]"""
        out = [(n, {d: s for d, s in self.att.get(self.who.get(pkey(n), ("",))[0], {}).items() if d >= self.lo and s and s not in ("W", "WH")}) for n in (v["n1"], v["n2"]) if n]
        return [x for x in out if x[1]]

    def run(self, k):
        a, n = self.att.get(k, {}), 0
        while a.get(self.day(self.lo, -n - 1)) in ("W", "WH"):
            n += 1
        return n

    def new(self, n, ref):
        """พขร. เข้างานยังไม่ถึง 4 เดือนในวันโหลด (Got 2026-12-28) / ยังไม่ลงวันเข้างาน แต่สถานะ = พนักงานใหม่ ก็เตือน / ไม่รู้ = บอกในรายละเอียด"""
        at, status = self.start.get(pkey(n), (None, ""))
        if not at:
            return ["warn", f"{n} สถานะพนักงาน = {status} แต่ยังไม่ได้ลงวันเข้างานในข้อมูลคน", NEW_TAG] if "ใหม่" in status else ["info", f"{n} ไม่มีวันเข้างานในข้อมูลคน จึงไม่รู้ว่าครบ {NEW_MONTHS} เดือนหรือยัง", ""]
        m, d, full = tenure(at, ref)
        if ref >= full:
            return None
        return ["warn", f"{n} เข้างานวันที่ {_dth(_fmt(at)[:10])} " + (f"นับถึงวันโหลดได้ {m} เดือน {d} วัน" if at <= ref else "ซึ่งหลังวันโหลด") + f" ยังไม่ถึง {NEW_MONTHS} เดือน (ครบวันที่ {_dth(_fmt(full)[:10])})", NEW_TAG]

    def get(self, v, t=None):
        """-> [[ระดับ, ข้อความ, ป้าย]] ของรถ v ถ้าไปเที่ยว t (ไม่มี t = ดูเฉพาะวันที่จัด)"""
        w = []
        days = sorted({x[:10] for x in (t["tload"], t.get("tpump")) if x}) if t else []
        days = days or [self.lo]
        ref = datetime.strptime(days[0], "%Y-%m-%d")

        def card(who, val):
            c = _card(val)
            left = (c - ref).days if c else None
            if left is not None and left < 0:
                w.append(["bad", f"บัตร TOP ของ{who} หมดอายุแล้ว ({val}) เข้าไทยออยล์ไม่ได้", "บัตร TOP หมด"])
            elif left is not None and left <= CARD_NEAR:
                w.append(["warn", f"บัตร TOP ของ{who} ใกล้หมด เหลือ {left} วัน ({val})", f"บัตร TOP เหลือ {left} วัน"])
            elif val == "":
                w.append(["info", f"ไม่มีวันหมดอายุบัตร TOP ของ{who} ในแอป", ""])
        is_top = not t or t["org"] == "TOP SR"
        for n in (v["n1"], v["n2"]):
            if not n:
                continue
            k, top = self.who.get(pkey(n), (None, None))
            if not k:
                w.append(["info", f"ไม่พบ {n} ในข้อมูลคน จึงเช็ควันลาและบัตร TOP ไม่ได้", ""])
                continue
            for d in [] if t else days:           # มีเที่ยวแล้ว: pair() เทียบวันลากับเวลาที่งานจบให้แล้ว
                s = self.att.get(k, {}).get(d, "")
                if s and s not in ("W", "WH"):
                    w.append(["warn", f"{n} ลงสถานะ {s} วันที่ {_dth(d)[:-5]}", f"พขร. {s}"])
            if is_top and top is not None:
                card(f" {n}", top)
            r = self.run(k)
            if r >= RUN_WARN:
                w.append(["warn", f"{n} ทำงานติดกัน {r} วัน ยังไม่มีวันหยุด", f"ทำงาน {r} วันติด"])
            elif r >= 7:
                w.append(["info", f"{n} ทำงานติดกัน {r} วัน", ""])
            x = self.new(n, ref)
            if x:
                w.append(x)
        x = self.log.get(v["vno"])
        for part, s in (("หัว", x["status"]), ("หาง", x["tstatus"])) if x else ():
            if config.vst(s) in config.VEHICLE_NOT_READY:
                w.append(["warn", f"สถานะ{part}รถ {v['vno']} = {config.vst(s)} (บันทึกวันที่ {_dth(x['date'])[:-5]})", f"รถไม่พร้อม ({config.vst(s)})"])
        if is_top and v["vno"] in self.car:
            card(f"รถ {v['vno']}", self.car[v["vno"]])
        seen, out = set(), []                     # พขร. 2 คนหัวข้อเดียวกัน = ป้ายเดียว (ข้อความครบ)
        for lv, text, tag in w:
            out.append([lv, text, "" if tag in seen else tag])
            seen.add(tag)
        return out


def spares(t, cur, trips, got, pool, haspos, chk, n=3):
    """รถคันอื่นที่ไปแทนได้โดยไม่ผิดกฎ (ถ้าคันนั้นมีงานอยู่ = สลับกัน และอีกเที่ยวต้องไม่ผิดกฎด้วย) -> [{vno, row, tags}]"""
    at, T, out = {v: r for r, v in got.items()}, {x["row"]: x for x in trips}, []
    bad = lambda w: any(x[0] == "bad" for x in w)  # noqa: E731
    for v in pool:
        if cur and v["vno"] == cur["vno"]:
            continue
        c, w = pair(t, v, haspos)
        u = T.get(at.get(v["vno"]))
        if bad(w) or (haspos and not v["back"]) or (u and (u["gone"] or not cur)):
            continue
        if u:
            c2, w2 = pair(u, cur, haspos)
            if bad(w2):
                continue
            c += c2 - pair(u, v, haspos)[0] + C_CHANGE
        out.append((c, v["vno"], u["row"] if u else 0, [x[2] for x in w if x[2]], v))
    return [{"vno": v, "row": r, "tags": g + [x[2] for x in chk.get(o, t) if x[2]]} for _, v, r, g, o in sorted(out, key=lambda x: x[:3])[:n]]


def build(user, kms=None, assign=None, opts=None, sh=None, now=None, road=None, rest=None, trk=None):
    """จัดรถ + แก้รถที่ใส่มาแล้ว / assign = {แถวเที่ยว: เบอร์รถ} ที่เลือกเอง -> ไม่จัดใหม่ แค่ตรวจกฎซ้ำ (แถวที่ไม่ส่งมา = รถเดิมในไฟล์)
    opts: past = ตรวจเที่ยวที่เลยเวลาโหลดแล้วด้วย (ไม่ใช้พิกัดปัจจุบัน) / base = {แถว: รถที่ระบบจัดให้รอบแรก}"""
    _guard(user)
    opts = opts if isinstance(opts, dict) else {}
    pump, pat = _pump()
    km, _ = _load("dsp_km")
    if not pump or not km:
        raise AppError("อัพให้ครบ 2 ไฟล์ก่อน: ตารางปั๊ม และไฟล์ KM")
    kms = kms if isinstance(kms, dict) else {}
    notes = []
    coords = [(r["name"], r["lat"], r["lng"]) for r in db.query("select name, lat, lng from stations")]
    book = KmBook(km["stations"], coords)
    now = now or _now()
    d, lastkm = pump["date"], max([t[1] for t in km["trips"] if t[1] < pump["date"]] or [""])
    pos, sheet = _pos_snap(pat) if isinstance(assign, dict) and not opts.get("fresh") else (None, None)
    if not pos:
        # อ่านชีตรายงานไปพร้อมกับชีตพิกัด (ไม่ต้องรอต่อคิว)
        ask = ThreadPoolExecutor(1).submit(jobs.read, d, lastkm, notes, trk) if trk or not sh else None
        pos = read_positions(notes, sh, now)
        if pos:
            vnos = list(dict.fromkeys([v["vno"] for v in pump["vehicles"]] + [t["vno"] for t in pump["trips"] if t["vno"]]))
            add_road(pos, vnos, now, notes, road)
            add_load(pos, vnos, sorted({t["org"] for t in pump["trips"]}), now, road and (lambda pts, _org: [None] * len(pts)))
            if rest or not sh:
                add_rest(pos, now, rest, notes)
        sheet = ask.result() if ask else None
        if pos:
            _save("dsp_pos", {"pump": pat, "at": _fmt(now), "jobs": sheet, "pos": {v: {**pos[v], "back": _fmt(pos[v]["back"])} for v in vnos if v in pos}}, {"n": len(pos)}, user)
    vtype = vehicle_types()
    # ประวัติรถ (ก่อนวันที่จัด)
    hist, today, bywho, first = {}, {}, {}, min((t[1] for t in km["trips"]), default=d)
    for v, day, tm, k, to, ref, *who in km["trips"]:
        x = {"d": day, "t": tm, "km": k, "band": band(k), "to": to, "ref": ref, "v": v, "who": {pkey(n) for n in who[0]} if who else set()}
        (hist if day < d else today).setdefault(v, []).append(x)
        if day < d:
            for n in x["who"]:
                bywho.setdefault(n, []).append(x)
    # เที่ยวในชีตรายงานที่ยังไม่มีในไฟล์ KM = ประวัติล่าสุดที่ KM ยังไม่รู้
    find = lambda org, name: book.find("TOP SR" if org == "TOP" else "คลังNK" if "NK" in org else "คลังLLK" if "LLK" in org else org, name)[0]  # noqa: E731
    before = lambda x: (x["day"], x["rnd"].zfill(2)) < (d, str_(pump["round"]).zfill(2) if pump["round"] else "")  # noqa: E731
    refs, prior, same_day = {t[5] for t in km["trips"]}, {}, {}
    for x in sheet or []:
        (prior if before(x) else same_day).setdefault(x["v"], []).append(x)
        ks = [(find(x["org"], s[0]) or 0, s[0]) for s in x["st"]]
        if not before(x) or x["ref"] in refs or not ks or not max(ks)[0]:
            continue
        t0 = x["out"] or x["load"]
        y = {"d": x["day"], "t": t0[11:] if t0[:10] == x["day"] else x["load"][11:], "km": max(ks)[0], "band": band(max(ks)[0]), "to": max(ks)[1], "ref": x["ref"], "v": x["v"], "who": {pkey(n) for n in x["who"]}}
        hist.setdefault(x["v"], []).append(y)
        for n in y["who"]:
            bywho.setdefault(n, []).append(y)
    for h in hist.values():
        h.sort(key=lambda x: (x["d"], x["t"], x["ref"]))
    if hist and not bywho:
        notes.append("ข้อมูล KM ที่เก็บไว้ยังไม่มีชื่อ พขร. จึงยังนับ กม. ตามคนไม่ได้ อัพไฟล์ KM ของเดือนนี้ใหม่ 1 ครั้ง")
    lastday = max([lastkm] + [x["day"] for v in prior.values() for x in v if x["day"] < d])
    if not lastday:
        notes.append(f"ไฟล์ KM ไม่มีเที่ยวก่อนวันที่ {_dth(d)} จึงยังเช็คสายซ้ำไม่ได้ อัพไฟล์ KM ของวันก่อนหน้าเพิ่มได้ ข้อมูลที่อัพไว้แล้วไม่หาย")
    elif (datetime.strptime(d, "%Y-%m-%d") - datetime.strptime(lastday, "%Y-%m-%d")).days > 1:
        notes.append(f"ไฟล์ KM มีข้อมูลถึงวันที่ {_dth(lastday)} แต่กำลังจัดของวันที่ {_dth(d)} เที่ยวล่าสุดอาจไม่ครบ ควรอัพไฟล์ KM ใหม่")
    elif lastkm and (datetime.strptime(d, "%Y-%m-%d") - datetime.strptime(lastkm, "%Y-%m-%d")).days > 1:
        notes.append(f"ไฟล์ KM มีข้อมูลถึงวันที่ {_dth(lastkm)} เที่ยวหลังจากนั้นใช้จากชีตรายงานสถานะรถ (มีเฉพาะงานปั๊ม) ถ้ามีงานโอนด้วยควรอัพไฟล์ KM ใหม่")
    past, tnow = bool(opts.get("past")), _fmt(now)
    if not past and all(t["tload"] and t["tload"] <= tnow for t in pump["trips"]) and max(t["tload"] for t in pump["trips"])[:10] < tnow[:10]:
        past = True                              # ไฟล์ของวันก่อน: พิกัดตอนนี้บอกไม่ได้ว่าตอนนั้นทันไหม (เคยขึ้น "ไม่ทันโหลด" ทั้งไฟล์)
        notes.append(f"ทุกเที่ยวในไฟล์วันที่ {_dth(d)} เลยเวลาโหลดแล้ว จึงเช็คแบบไม่ใช้พิกัดรถตอนนี้ ถ้าจะจัดวันใหม่ ให้อัพตารางปั๊มของวันนั้นก่อน")
    base = opts.get("base") if isinstance(opts.get("base"), dict) and isinstance(assign, dict) else {}
    count = Counter(t["vno"] for t in pump["trips"] if t["vno"])
    twin = {v for v, n in count.items() if n > 1}
    if twin:
        notes.append("รถที่อยู่ 2 เที่ยวในไฟล์ ระบบไม่แก้ให้ ต้องเช็คเอง: " + ", ".join(sorted(twin)))
    dup = [v["vno"] for v in pump["vehicles"] if v["vno"] in count]
    if dup:
        notes.append("รถที่มีงานข้างบนแล้ว ไม่เอามาจัดซ้ำ: " + ", ".join(dict.fromkeys(dup)))
    intrip = [{"row": t["row"], "vno": t["vno"], "tload": t["tload"], "n1": t["n1"], "n2": t["n2"], "nd": _ndrivers(t["n1"], t["n2"]), "k1": t["k1"],
               "k2": t["k2"], "slots": t["vslots"], "vol": t["vol"], "plate": t["plate"], "note": "", "trip": t["row"]} for t in pump["trips"] if count.get(t["vno"]) == 1]
    veh, seen = [], set()
    for v in intrip + [v for v in pump["vehicles"] if v["vno"] not in count]:
        if v["vno"] in seen:
            notes.append(f"รถ {v['vno']} มี 2 แถวข้างล่าง ใช้แถวแรก")
            continue
        seen.add(v["vno"])
        h = hist.get(v["vno"], [])
        mon = [x for x in h if x["d"][:7] == d[:7]]
        p = (pos or {}).get(v["vno"])
        me = {pkey(n) for n in (v["n1"], v["n2"]) if n}
        # เที่ยวของรถคันนี้ + เที่ยวที่ พขร. คู่นี้ไปขับคันอื่น
        both = sorted({(x["v"], x["ref"]): x for x in [*h, *(x for n in me for x in bywho.get(n, []))]}.values(), key=lambda x: (x["d"], x["t"], x["ref"]))
        mine = [x for x in both if x["who"] & me] or both
        minem = [x for x in mine if x["d"][:7] == d[:7]]
        single, last = v["nd"] == 1, next((x for x in reversed(both) if not x["who"] or x["who"] & me), None)
        # ชีตรายงานรู้ว่าเที่ยวก่อนจบหรือยัง / ไม่มีเที่ยวของรถคันนี้ในชีต = ดูจากไฟล์ KM เหมือนเดิม
        mine2 = prior.get(v["vno"], [])
        begun = any(jobs.started(x) for x in same_day.get(v["vno"], []))         # เริ่มงานของรอบนี้แล้ว = งานก่อนหน้าจบแล้ว
        wait = jobs.unfinished(mine2, p, now, find, lambda n: book.coords.get(name_key(n)), v["nd"]) if mine2 and p and not begun else []
        out = outbound(p, h, now, single) if p and not p["old"] and not mine2 else None
        ran = next(((s, x) for x in reversed([*h, *today.get(v["vno"], [])]) for s in [_start(x)] if s and s <= now), None)
        stop = _dmy(p.get("since", "")) if p else None
        if ran and stop and stop < ran[0] and p["km"] <= HOME_KM and not (p.get("real") or {}).get("seen"):
            # ชีตพิกัดยังนับเวลาจอดต่อจากก่อนออกเที่ยวล่าสุด = เริ่มจอดจริงไม่ก่อนเวลาที่วิ่งเที่ยวนั้นจบ
            k = 2 * (ran[1]["km"] or 0) / SPEED
            p["since"] = min(now, ran[0] + timedelta(hours=drive(k)[0] if single else k)).strftime("%d/%m/%Y, %H:%M")
        work, prev = None, last_crew(me, h, mine2)
        other = single and prev and prev["same"] is False      # รถขับ 1 คน ที่รอบก่อนคนอื่นขับ
        if wait:
            r = wait[-1]
            b = max(_pdt(r["back"]), p["back"]) if p["back"] and not p["old"] else _pdt(r["back"])
            p.update(back=b, out=f"งาน {r['trip']}", jobs=[{**x, "text": jobs.text(x)} for x in wait])
            work = (r["used"], b, r["bank"]) if single else None
        elif out:
            p.update(back=out, out=f"{h[-1]['to']} {h[-1]['km']:.0f} กม.")
            work = (_in_cycle(2 * h[-1]["km"] / SPEED), out) if single else None
        elif single:
            b, *work = duty(p, h[-1] if other and h else last, now)
            if other and prev["n"] > 1 and p:
                b = p["back"]                    # รอบก่อนขับ 2 คน ขากลับไม่ต้องพัก
            if p and b:
                p["rest"] = round((b - p["back"]).total_seconds() / 3600, 1) if not p["old"] else 0
                p["back"] = b
        solo = next((x for x in reversed(both) if x["who"] & me), None) if other else None
        if other:                                # เวลาขับในรอบต้องนับจากเที่ยวของเขาเอง ไม่ใช่ของคนที่ขับรถคันนี้รอบก่อน
            work = duty(None, solo, now)[1:] if solo else (0, None)
        gap = parked([x["d"] for x in both], d, first)
        veh.append({**v, "hist": [{k: x[k] for k in ("d", "t", "km", "band", "to", "ref")} | {"kind": kind(x["km"])} | ({"v": x["v"]} if x["v"] != v["vno"] else {}) for x in both[-5:]],
                    "all": both, "mine": mine, "duty": work, "before": prev and {**prev, "own": f"รถ {solo['v']} {solo['to']}" if solo and solo["v"] != v["vno"] else ""}, "gap": gap, "away": gap >= PARKED_DAYS,
                    "crew": [{"n": n, "km": sum(x["km"] for x in y) * 2, "trips": len(y), "v": sorted({x["v"] for x in y})} for n in (v["n1"], v["n2"]) if n
                             for y in [[x for x in bywho.get(pkey(n), []) if x["d"][:7] == d[:7]]]] if bywho else [],
                    "prev": loaded(d, mine2, h), "dayKm": sum(x["km"] for x in minem) / max(1, len({x["d"] for x in minem})), "monKm": sum(x["km"] for x in mon) * 2, "vtype": vtype.get(v["vno"], ""), "mon": {b: sum(1 for x in mon if kind(x["km"]) == b) for b in KIND_TH},
                    "pos": p and {**{k: x for k, x in p.items() if k not in ("at", "line")}, "back": _fmt(p["back"])}, "back": p["back"] if p and (wait or not p["old"]) else None, "wait": wait[-1] if wait else None,
                    "today": [x["ref"] for x in today.get(v["vno"], [])]})
    for v in veh:                                 # รถที่ออกไปแล้ว พิกัดตอนนี้คือระหว่างทาง เอามาเช็คว่ากลับทันไม่ได้
        if past or (v.get("trip") and v["tload"] and v["tload"] <= tnow):
            v["back"] = v["duty"] = None
    low = low_sr({**hist, **{v["vno"]: v.pop("all") for v in veh}}, vtype, d)
    for v in veh:
        v["low"] = low.get(v["vno"], "")
    # วัดจาก กม. ของ พขร. ต่อวันที่วิ่งจริง / รถที่จอดนานแล้วเพิ่งกลับมา = ค่ากลาง จัดตามปกติ (Got 2026-12-26)
    order = sorted((v for v in veh if not v["away"]), key=lambda v: v["dayKm"])
    for v in veh:
        v["rank"] = .5
    for i, v in enumerate(order):
        v["rank"] = i / max(1, len(order) - 1)       # 0 = วิ่งน้อยสุด
    since30 = (datetime.strptime(d, "%Y-%m-%d") - timedelta(days=SHARE_DAYS)).strftime("%Y-%m-%d")
    two = [v for v in veh if v["nd"] > 1 and v["vtype"] != SR_TYPE]
    for name, long in (("share", ("xfar",)), ("long", ("far", "xfar"))):
        n = {v["vno"]: sum(1 for x in v["mine"] if x["d"] >= since30 and kind(x["km"]) in long) for v in two}
        here = [n[v["vno"]] for v in two if not v["away"]]
        for v in two:                             # รถที่จอดนานแล้วกลับมา = ค่ากลาง ไม่เร่งให้
            v[name] = (median(here) if v["away"] and here else n[v["vno"]], min(here, default=0))
    tl = [t["tload"][:10] for t in pump["trips"] if t["tload"]] + [d]
    far = max(tl + [t["tpump"][:10] for t in pump["trips"] if t["tpump"]])
    chk = Checks(veh, d, (datetime.strptime(far, "%Y-%m-%d") + timedelta(days=3)).strftime("%Y-%m-%d"))     # เผื่อวันขากลับ
    for v in veh:
        v["off"] = chk.off(v)
    slots = [t["tload"] for t in pump["trips"] if t["tload"]]
    trips, top, first_load = [], max(slots, default=""), min(slots, default="")
    for t in pump["trips"]:
        parts = []
        for x in t["dests"]:
            k, how = book.find(t["org"], x)
            parts.append({"name": x, "km": k, "how": how})
        typed = _n(kms.get(str(t["row"])))
        ks = [x["km"] for x in parts if x["km"]]
        k = typed if typed and typed > 0 else max(ks) if ks else None
        far = max((x for x in parts if x["km"]), key=lambda x: x["km"], default=None)
        miss = [x["name"] for x in parts if not x["km"]]
        how = "พิมพ์เอง" if typed and typed > 0 else (far["how"] if far else "") + (f"{' · ' if far and far['how'] else ''}ไม่มีกม.: {', '.join(miss)}" if miss and far else "")
        # ปั๊มแรกที่ถึงอย่างน้อยก็ปั๊มที่ใกล้สุด: เวลาถึงปั๊มเร็วกว่าขับตรงไปแห่งนั้น = เวลาในไฟล์ผิด รถคันไหนก็ไปไม่ทัน
        a, b = (_pdt(x) if x else None for x in (t["tload"], t["tpump"]))
        one = min(ks) if ks and not (typed and typed > 0) else k
        tight = bool(a and b and (b < a or one and b < a + timedelta(hours=one / SPEED - TP_OK)))
        trips.append({**t, "tight": tight, "near": one, "first": k if typed and typed > 0 else parts[0]["km"] if parts else None, "last": top, "open": first_load, "km": k, "band": band(k), "how": how, "parts": parts, "fixed": t["vno"] in twin,
                      "old": t["vno"] or _vno(base.get(str(t["row"]))), "gone": bool(t["vno"] and t["tload"] and t["tload"] <= tnow)})
    haspos = pos is not None and not past
    blind = [f"{v['vno']} ({'GPS ล่าสุด ' + _fmt(_pdt(v['pos']['gps']))[-5:] + ' น. ' + _dth(v['pos']['gps'][:10])[:-5] if v['pos'] and v['pos']['gps'] else 'ไม่มีในชีตพิกัด'})" for v in veh
             if haspos and not v["back"] and not (v.get("trip") and v["tload"] and v["tload"] <= tnow)]
    if blind:
        notes.append(f"รถไม่มีพิกัด GPS ตอนนี้ {len(blind)} คัน: {', '.join(blind)} · เช็คไม่ได้ว่ากลับทันโหลดไหม ระบบจึงเลือกหลังรถที่รู้ว่าพร้อม ควรโทรเช็คก่อน")
    who = {}
    for v in veh:
        for n in {v["n1"], v["n2"]} - {""}:
            who.setdefault(re.sub(r"\s", "", n), []).append(v["vno"])
    twice = [f"{', '.join(x)}" for x in who.values() if len(x) > 1]
    if twice:
        notes.append("พขร. ชื่อเดียวกันอยู่ในรถมากกว่า 1 คัน: รถ " + " / ".join(twice))
    pool, todo = veh, [t for t in trips if not t["fixed"]]
    got, first, saved, held = {}, {}, {}, {}
    if isinstance(assign, dict) and isinstance(opts.get("first"), dict):
        first = {t["row"]: _vno(opts["first"].get(str(t["row"]))) for t in trips if not t["vno"]}
    by = {v["vno"]: v for v in pool}
    if isinstance(assign, dict):
        used = set()
        sent = {t["row"]: _vno(assign[str(t["row"])]) for t in todo if str(t["row"]) in assign}
        for r, x in [*sent.items(), *((t["row"], t["vno"]) for t in todo if t["row"] not in sent)]:
            if x and x in by and x not in used:
                used.add(x)
                got[r] = x
    elif todo:
        gone = {t["vno"] for t in todo if t["gone"] and not past}
        got = {t["row"]: t["vno"] for t in todo if t["vno"] in gone}
        got |= arrange([t for t in todo if t["row"] not in got], [v for v in pool if v["vno"] not in gone], haspos, first)
        rv = Review([t for t in todo if t["vno"] not in gone], [v for v in pool if v["vno"] not in gone], got, haspos)
        rv.settle()
        while more := rv.fair():                 # แต่ละรอบ settle ต้องลดปัญหาจริง และ fair ไม่เพิ่มปัญหา จึงจบแน่
            saved |= more
            if not rv.settle():
                break
        held = rv.held
        saved |= rv.rescue() if haspos else {}
        file = {t["row"] for t in trips if t["vno"]}
        for g in groups(first, got):             # สลับกันเองในเที่ยวที่ไฟล์ยังว่าง = การจัดรอบแรก ไม่ใช่การแก้
            if not file & set(g):
                first.update({x: got.get(x, "") for x in g})
    dest = {t["row"]: {name_key(x).removesuffix("1") for x in t["dests"]} for t in trips}

    def own(v):
        """เที่ยววันนี้ในไฟล์ KM = ใบงานของเที่ยวที่รถคันนี้อยู่ในตารางปั๊มเอง (SAP เติมเลข 1 ท้ายชื่อปั๊มบางแห่ง)"""
        return any(name_key(x["to"]).removesuffix("1") in dest.get(v.get("trip"), ()) for x in today[v["vno"]])
    review = Review([t for t in todo if past or not t["gone"]], pool, got, haspos)
    review.held = held
    due = {} if past else {r: x for r, x in review.turns().items() if r not in saved}       # เลือกรถเอง: คันที่จอดใกล้เคียงกันและได้ไกล/ไกลมากน้อยกว่า
    same = {n: sorted({x for x in vs if x in got.values()}) for n, vs in who.items()}      # คนเดียวกันได้งาน 2 คัน
    idle = [v for v in pool if v["vno"] not in got.values()]
    # คนที่ไปเป็นคนขับที่ 2 ได้: พขร. ของรถที่ยังไม่ได้งาน และไม่ได้ลา/หยุด
    helper = [f"{v['n1'] or v['n2']} (รถ {v['vno']})" for v in idle if v["nd"] and all(not x[2].startswith("พขร. ") for x in chk.get(v))]
    rows, rep, moves = [], {"near": 0, "far": 0, "xfar": 0}, []
    since = _pdt(pat) or now
    for t in trips:
        v = by.get(got.get(t["row"], ""))
        w, arr, st, gt = [], None, None, None
        if t["fixed"]:
            w.append(["warn", f"รถ {t['vno']} อยู่ {count[t['vno']]} เที่ยวในไฟล์", "รถซ้ำในไฟล์"])
        elif not v:
            w.append(["bad", "ยังไม่มีรถ" + ("" if idle else " (รถในไฟล์ไม่พอกับจำนวนเที่ยว)"), "ยังไม่มีรถ"])
        else:
            w += pair(t, v, haspos)[1]
            if saved.get(t["row"], ("",))[0] == v["vno"]:
                w.append(["info", saved[t["row"]][1], ""])
            elif t["row"] in due and t["band"] == "far":
                w.append(["info", f"รถ {due[t['row']]} จอดต่างกันไม่เกิน {PARK_EVEN} ชม. และถึงคิวไกล/ไกลมากกว่าคันนี้", ""])
            if t["band"] == "far" and v["nd"] == 1 and helper:
                w.append(["info", "เพิ่มเป็นคนขับที่ 2 ได้ จากรถที่ยังไม่ได้งาน: " + ", ".join(helper[:6]), ""])
            # ชีตรายงานมีเวลาของเที่ยวนี้แล้ว = ใช้แทนชีตพิกัด (ชีตพิกัดล้างเวลาทุกวัน 21:00)
            mark = next((x for x in same_day.get(v["vno"], []) if x["day"] == d and jobs.same(x, dest[t["row"]])), None)
            va = v
            if mark and v["pos"] and (mark["yard"] or mark["enter"]):
                w = [x for x in w if x[2] not in ("ไม่ทันโหลด", "เฉียดเวลา", "พักไม่พอ", "ถึงปั๊มช้า") and "คาดว่าถึงปั๊มแรก" not in x[1]]        # เริ่มเที่ยวนี้แล้วจริง ไม่ต้องคาดเวลาจากพิกัด
                va = {**v, "trip": t["row"], "pos": {**v["pos"], "plant": "", "depotAt": mark["yard"], "enterAt": mark["enter"], "in": [x for x in (mark["yard"], mark["enter"]) if x], "entered": bool(mark["enter"])}}
            arr = arrive(t, va, now, haspos, since) if pos is not None else None
            if pos is not None:
                st, gt = status(v["pos"], t["org"]), gate(t, va, now, since)
            for x in [] if past or (t["gone"] and v.get("trip")) else (v["pos"] or {}).get("jobs", []):
                w.append(["info", x["text"], f"ยังไม่จบงาน {x['trip']}"])
            for x in same_day.get(v["vno"], []):
                u = next((u for u in trips if jobs.same(x, dest[u["row"]])), None)
                if x["day"] == d and not u:
                    w.append(["warn", f"ในชีตรายงาน รถคันนี้มีงานอื่นวันที่ {_dth(d)}: {x['depot']} {'+'.join(s[0] for s in x['st'])} โหลด {x['load'][-5:]}", "มีงานอื่นวันนี้"])
                elif u and u["row"] != t["row"]:
                    w.append(["info", f"ในชีตรายงาน รถคันนี้ลงไว้เที่ยว {u['depot']} ลำดับ {u['seq']} {u['raw']}", ""])
            if arr and arr["s"] in ("go", "home") and arr["lv"] == "bad" and all(x[2] != "ไม่ทันโหลด" for x in w):
                w.append(["warn", f"รถน่าจะถึงจุดโหลด {arr['t'][-5:]} น. ช้ากว่าเวลาโหลด {_hm(arr['d'] / 60)}", "ถึงจุดโหลดช้า"])
            kept = v.get("trip") == t["row"]
            mv = None if v.get("trip") else move_reason(t, v, todo, pool)
            if v.get("trip") and v["tload"] and t["tload"] and v["tload"] != t["tload"]:
                h = _hours(_pdt(v["tload"]), _pdt(t["tload"]))
                x = f"{'ช้าลง' if h > 0 else 'เร็วขึ้น'} {_hm(abs(h))}"
                w.append(["info" if h > 0 else "warn", f"รถ {v['vno']} เดิมโหลด {v['tload'][-5:]} มาโหลด {t['tload'][-5:]} ({x})" +
                          ("" if h > 0 else " · เช็คเวลาพักคนขับ"), x])
            if mv:
                moves.append(mv)
                w.append(["warn" if mv["early"] else "info", f"รถตั้งไว้ {mv['from'][-5:]} มารับงานโหลด {mv['to'][-5:]} เพราะ {mv['why']}" +
                          (" · เช็คเวลาพักคนขับ" if mv["early"] else ""), f"รถตั้งไว้ {mv['from'][-5:]}"])
            if v["hist"] and kind(t["km"]) in rep and kind(v["hist"][-1]["km"]) == kind(t["km"]) and not (t["band"] == "near" and v["vtype"] == SR_TYPE):
                rep[kind(t["km"])] += 1
            if not (t["gone"] and not past):
                x = review.tried(t)
                if x:
                    w.append(["info", x, ""])
                for n in dict.fromkeys(x for x in (v["n1"], v["n2"]) if x):
                    o = [x for x in same.get(re.sub(r"\s", "", n), []) if x != v["vno"]]
                    if o:
                        w.append(["warn", f"{n} มีชื่ออยู่ในรถ {', '.join(o)} ที่ได้งานวันนี้ด้วย ให้เช็คว่าใครขับคันไหน", "คนขับซ้ำ 2 คัน"])
                q, f = v["before"] or {}, (v["duty"] or (0, None))[1]
                if q.get("own") and f and t["tload"] and f > _pdt(t["tload"]) and not past:
                    w.append(["warn", f"{v['n1'] or v['n2']} เที่ยวล่าสุดไปกับ{q['own']} คาดว่ากลับ {_fmt(f)[-5:]} น. ({f.day}/{f.month}) หลังเวลาโหลดเที่ยวนี้", "คนขับยังไม่กลับ"])
                w += chk.get(v, t)
                w += [] if past else over(v)     # ตรวจย้อนหลัง: เวลาขับจาก GPS คือของตอนนี้ ไม่ใช่ของวันนั้น
            if v["away"] and v["hist"]:
                w.append(["info", f"รถและ พขร. ไม่มีเที่ยวติดกัน {v['gap']} วัน ใน 14 วันล่าสุด จัดตามปกติ ไม่เร่งให้สายยาว", ""])
            if not v["hist"] and lastday:
                w.append(["warn", "ไม่มีประวัติรถคันนี้ในไฟล์ KM", "ไม่มีประวัติ"])
            if v["today"] and own(v):
                w.append(["info", f"มีใบงานใน SAP แล้ว ({', '.join(v['today'][:3])}) " + ("ถ้าเปลี่ยนรถต้องแก้ใน SAP ด้วย" if kept else "ของเที่ยวเดิม ต้องแก้ใน SAP ด้วย"), ""])
            elif v["today"]:
                w.append(["warn", f"รถคันนี้มีเที่ยววันที่ {_dth(d)} ในไฟล์ KM แล้ว ({', '.join(v['today'][:3])})", "มีเที่ยววันนี้แล้ว"])
            if not haspos or (kept and t["gone"]):
                pass
            elif not v["pos"]:
                w.append(["warn", "ไม่มีพิกัดรถคันนี้ในชีต", "ไม่มีพิกัด"])
            elif v["pos"]["old"] and not v["wait"]:
                w.append(["warn", f"พิกัดเก่า (GPS ล่าสุด {v['pos']['gps'] or '-'}) ใช้เช็คเวลาไม่ได้", "พิกัดเก่า"])
            elif v["pos"].get("jobs"):
                pass
            elif v["pos"].get("out"):
                w.append(["info", f"น่าจะยังไปส่งไม่ถึง ({v['pos']['out']}) คิดเวลากลับแบบไป-กลับ", ""])
            elif t["org"] in v["pos"].get("here", ()) and t["tload"] and v["back"] and _hours(v["back"], _pdt(t["tload"])) < 8 and not (kept and _hours(now, _pdt(t["tload"])) < 3):
                w.append(["warn", "ตอนนี้รถอยู่ที่จุดโหลด อาจกำลังไปเที่ยวก่อนหน้า ให้เช็คว่ากลับทัน", "รถอยู่จุดโหลด"])
        if t["hold"]:
            w.append(["warn", "งานรอแก้ไขออเดอร์", "รอแก้ออเดอร์"])
        if t["tight"]:
            a, b = _pdt(t["tload"]), _pdt(t["tpump"])
            w.append(["bad" if b < a else "warn", f"เวลาในไฟล์: โหลด {t['tload'][-5:]} ({a.day}/{a.month}) ถึงปั๊ม {t['tpump'][-5:]} ({b.day}/{b.month}) " +
                      ("ถึงปั๊มก่อนเวลาโหลด" if b < a else f"ห่างกันแค่ {_hm(_hours(a, b))} แต่ปั๊มที่ใกล้สุด {t['near']:.0f} กม. ต้องขับ {_hm(t['near'] / SPEED)}") + " เปลี่ยนรถก็ไม่ช่วย ต้องแก้เวลาในไฟล์", "เวลาถึงปั๊มผิด"])
        if not t["km"] and not v and not t["fixed"]:
            w.append(["warn", "ไม่รู้ กม. ของเที่ยวนี้", "ไม่รู้ กม."])
        rows.append({k: t[k] for k in ("row", "depot", "seq", "tload", "tpump", "raw", "km", "band", "how", "fixed", "hold", "old", "gone")} |
                    {"kind": kind(t["km"]), "file": bool(t["vno"]), "vno": t["vno"] if t["fixed"] else (v["vno"] if v else ""), "w": w, "n1": t["n1"], "n2": t["n2"],
                     "arr": arr, "now": st, "gate": gt, "pick": t["pick"], "parts": t["parts"], "alts": [] if t["fixed"] or (t["gone"] and not past) else spares(t, v, trips, got, pool, haspos, chk)})
    vout = [{k: v[k] for k in ("row", "vno", "tload", "n1", "n2", "nd", "k1", "k2", "vtype", "low", "slots", "vol", "plate", "hist", "monKm", "mon", "pos", "crew", "prev", "before")} |
            {"used": v["vno"] in got.values(), "fixed": False, "chk": [] if v["vno"] in got.values() else chk.get(v)} for v in veh]
    lv = [("bad" if any(x[0] == "bad" for x in r["w"]) else "warn" if any(x[0] == "warn" for x in r["w"]) else "ok") for r in rows]
    summ = {"trips": len(rows), "done": sum(1 for r in rows if r["vno"]), "empty": sum(1 for r in rows if not r["vno"]),
            "left": sum(1 for v in vout if not v["used"] and not v["fixed"]), "bad": lv.count("bad"), "warn": lv.count("warn"),
            "band": {b: sum(1 for r in rows if r["kind"] == b) for b in KIND_TH}, "repeat": rep, "share": {"days": SHARE_DAYS, "all": len(two), "none": [v["vno"] for v in two if v["share"][0] == 0 and not v["away"]]},
            "arr": {k: sum(1 for r in rows if r["arr"] and r["arr"]["s"] == k) for k in ("at", "go", "home")} |
            {"late": sum(1 for r in rows if r["arr"] and r["arr"]["s"] in ("go", "home") and r["arr"]["lv"] == "bad")},
            "gate": {k: sum(1 for r in rows if r["gate"] and r["gate"]["s"] == k) for k in ("in", "done", "wait", "no")},
            "chk": {k: sum(1 for r in rows if any(x[2].startswith(p) for x in r["w"])) for k, p in
                    (("solo", "ขับ 1 ไปไกล"), ("leave", "พขร. "), ("car", "รถไม่พร้อม"), ("top", "บัตร TOP หมด"), ("soon", "บัตร TOP เหลือ"), ("run", "ทำงาน "), ("new", NEW_TAG), ("rest", "พักไม่พอ"), ("order", "เมื่อวานโหลด"), ("tp", "เวลาถึงปั๊มผิด"), ("pump", "ถึงปั๊มช้า"), ("tight", "เฉียดเวลา"), ("wait", "จอดรอ"), ("gps", ("ไม่มีพิกัด", "พิกัดเก่า")))},
            "wait": sum(1 for r in rows if (by.get(r["vno"], {}).get("pos") or {}).get("jobs")) if sheet is not None else None,
            "singleMid": sum(1 for r in rows if r["band"] == "mid" and by.get(r["vno"], {}).get("nd") == 1)}
    return {"date": d, "round": pump["round"], "rows": rows, "vehicles": vout, "notes": notes, "sum": summ, "moves": moves, "audit": audit(rows, trips, by, chk, pos, sheet, prior, past, due),
            "changes": changes(trips, got, by, haspos, first), "first": {str(t["row"]): first.get(t["row"], "") for t in trips if not t["vno"]}, "file": sum(1 for t in trips if t["vno"]), "gone": sum(1 for t in trips if t["gone"]), "past": past,
            "pos": pos is not None, "posAt": (_load("dsp_pos")[0] or {}).get("at", "") if pos is not None else "", "at": now_()[:16], "pumpAt": pat}


def _dth(d):
    return f"{int(d[8:])}/{int(d[5:7])}/{d[:4]}"


# ===================== ไฟล์ออก: แก้เฉพาะช่องที่ย้าย สูตรเดิมทุกช่อง =====================
ROW_RE = r'<row\b[^>]*?\br="%d"[^>]*?(?:/>|>.*?</row>)'
CELL_RE = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)


def _cells(rowxml):
    out = []
    for m in CELL_RE.finditer(rowxml):
        ref = re.search(r'\br="([A-Z]+)\d+"', m[1])
        out.append([ref[1] if ref else "", m[1], m[2] or ""])
    return out


def _val(attrs, inner):
    """ค่าของเซลล์ (ไม่รวมสูตร) -> (t, <v>/<is>)"""
    t = re.search(r'\bt="(\w+)"', attrs)
    return (t[1] if t else ""), "".join(re.findall(r"<v\b[^>]*>.*?</v>|<v\b[^>]*/>|<is>.*?</is>", inner, re.S))


def _put(attrs, f, val):
    t, v = val
    a = re.sub(r'\s*\bt="\w+"', "", attrs).rstrip()
    if v and t:
        a += f' t="{t}"'
    return f"<c{a}>{f}{v}</c>" if f or v else f"<c{a}/>"


def _cn(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def _rebuild(rowxml, n, change):
    """change(คอลัมน์, attrs, สูตร, ค่าเดิม) -> ค่าใหม่ / need = คอลัมน์ที่ต้องมีแม้ไฟล์ไม่มีเซลล์"""
    m = re.match(r"(<row\b[^>]*?)\s*/>$", rowxml, re.S)
    if m:
        rowxml = m[1] + "></row>"
    top = re.match(r"<row\b[^>]*>", rowxml)[0]
    cells = _cells(rowxml)
    have = {c[0] for c in cells}
    for c in change["need"]:
        if c not in have:
            cells.append([c, f' r="{c}{n}"', ""])
    cells.sort(key=lambda c: _cn(c[0]))
    out = []
    for c, attrs, inner in cells:
        f = "".join(re.findall(r"<f\b[^>]*/>|<f\b[^>]*>.*?</f>", inner, re.S))
        out.append(_put(attrs, f, change["fn"](c, f, _val(attrs, inner))))
    return top + "".join(out) + "</row>"


def _col(j):
    from .sheets import col_letter
    return col_letter(j + 1)


def fill_xlsx(raw, pump, assign):
    """ย้าย เบอร์รถ + ลำดับคนขับ (พขร.1/2) ไปแถวเที่ยวที่ได้ (จากแถวข้างล่าง หรือสลับจากเที่ยวอื่น) / แถวข้างล่างที่ใช้แล้วว่างลง
    ถ้ารถเดิมของเที่ยวไม่มีงานแล้ว = ลงไปอยู่แถวข้างล่างที่ว่าง  assign ไม่มีแถวนั้น = รถเดิมในไฟล์
    ค่าที่สูตรเคยคิดไว้ (ชื่อ ทะเบียน เบอร์โทร ช่องน้ำมัน...) ขึ้นกับเบอร์รถของแถวตัวเองเท่านั้น จึงย้ายตามไปด้วย
    โปรแกรมที่ไม่คำนวณสูตรเอง (เช่นตอนอัพเข้าแท็บ TMS) จึงเห็นชื่อถูกต้องทันที"""
    c = pump["cols"]
    cv, cd, ct = _col(c["vno"]), _col(c["dest"]), _col(c["tload"]) if c.get("tload") is not None else ""
    kcols = [_col(c[k]) for k in ("k1", "k2") if c.get(k) is not None]
    trow = {t["row"]: t["vno"] for t in pump["trips"]}
    twin = {v for v, n in Counter(trow.values()).items() if v and n > 1}
    home = {v["vno"]: v["row"] for v in reversed(pump["vehicles"])} | {v: r for r, v in trow.items() if v}      # รถ -> แถวเดิมในไฟล์
    want = {int(r): v for r, v in assign.items() if int(r) in trow and trow[int(r)] not in twin and v != trow[int(r)]}
    want = {r: v for r, v in want.items() if not v or (v in home and v not in twin)}
    src = io.BytesIO(raw)
    zin = zipfile.ZipFile(src)
    wbx = zin.read("xl/workbook.xml").decode("utf-8")
    rel = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    path = None
    for m in re.finditer(r"<sheet\b[^>]*>", wbx):
        nm = re.search(r'\bname="([^"]*)"', m[0])
        if nm and _unesc(nm[1]) == pump["sheet"]:
            rid = re.search(r'\br:id="([^"]+)"', m[0])[1]
            r = next(x for x in re.findall(r"<Relationship\b[^>]*>", rel) if f'Id="{rid}"' in x)
            tg = re.search(r'Target="([^"]+)"', r)[1]
            path = tg.lstrip("/") if tg.startswith("/") else "xl/" + tg
    if not path:
        raise AppError("หาแผ่นงานตารางปั๊มในไฟล์เดิมไม่เจอ")
    xml = zin.read(path).decode("utf-8")
    find = lambda n: re.search(ROW_RE % n, xml, re.S)  # noqa: E731
    new, snap = {}, {}

    def cells(n):
        if n not in snap:
            m = find(n)
            if not m:
                raise AppError(f"แถว {n} ในไฟล์เดิมหาไม่เจอ")
            snap[n] = (m, {x[0]: _val(x[1], x[2]) for x in _cells(m[0])})
        return snap[n]

    def put(n, frm, clear=()):
        """แถว n ได้ค่ารถจากแถว frm (None = ไม่มีรถ) / clear = คอลัมน์ที่ลบค่าทิ้ง"""
        m, vals = cells(n)[0], cells(frm)[1] if frm else {}
        kc = [k for k in kcols if vals.get(k, ("", ""))[1]] if clear else kcols

        def fn(col, f, old):
            return ("", "") if col in clear else vals.get(col, ("", "")) if f or col in kcols or col == cv else old
        new[m.start()] = (m.end(), _rebuild(m[0], n, {"need": kc if clear else [cv, *kcols], "fn": fn}))
    final = {**trow, **want}
    freed = [v for r, v in trow.items() if r in want and v and v not in final.values()]       # รถที่ไม่มีงานแล้ว
    empty = next((r for r, v in want.items() if v and not trow[r]), None)                     # แถวเที่ยวที่ยังไม่มีรถ = ค่าว่างของสูตร
    for r, v in want.items():
        put(r, home[v] if v else empty)
    for v in want.values():
        if v and home[v] not in trow:
            if freed:
                put(home[v], home[freed.pop(0)])
            else:
                put(home[v], empty, clear=(cv, ct, cd))
    out, at = [], 0
    for s in sorted(new):
        out += [xml[at:s], new[s][1]]
        at = new[s][0]
    xml = "".join(out) + xml[at:]
    if "<calcPr" in wbx:                          # ให้ Excel คิดสูตรใหม่ทั้งไฟล์ตอนเปิด
        wbx = re.sub(r"<calcPr\b(?![^>]*fullCalcOnLoad)", '<calcPr fullCalcOnLoad="1"', wbx, count=1)
    else:
        for tag in ("<oleSize", "<customWorkbookViews", "<pivotCaches", "<extLst", "</workbook>"):
            if tag in wbx:
                wbx = wbx.replace(tag, '<calcPr fullCalcOnLoad="1"/>' + tag, 1)
                break
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for it in zin.infolist():
            data = xml.encode() if it.filename == path else wbx.encode() if it.filename == "xl/workbook.xml" else zin.read(it.filename)
            z.writestr(it.filename, data)
    return buf.getvalue()


def _unesc(s):
    from html import unescape
    return unescape(s)


def export(user, assign, at=None):
    """at = เวลาอัพตารางปั๊มที่หน้าเว็บใช้จัด ถ้ามีไฟล์ใหม่กว่านั้นแล้ว = ไม่ให้โหลด (เลขแถวไม่ตรงไฟล์)"""
    _guard(user)
    pump, pat = _pump()
    if not pump:
        raise AppError("ยังไม่มีตารางปั๊ม")
    if at and str_(at) != pat:
        raise AppError("มีการอัพตารางปั๊มใหม่หลังจากจัดรถชุดนี้ กดจัดรถใหม่ก่อนโหลดไฟล์")
    if not isinstance(assign, dict) or not any(assign.values()):
        raise AppError("ยังไม่ได้จัดรถเลย")
    assign = {str_(k): _vno(v) for k, v in assign.items()}
    orig = {str(t["row"]): t["vno"] for t in pump["trips"]}
    n = Counter(v for v in {**orig, **assign}.values() if v)
    if any(v and v != orig.get(k) and n[v] > 1 for k, v in assign.items()):
        raise AppError("มีรถคันเดียวกัน 2 เที่ยว แก้ก่อนโหลดไฟล์")
    r = db.one("select info from tms_store where k='dsp_pump'")
    name = re.sub(r"\.xlsx$", "", str_(r["info"].get("name")) or "ตารางปั๊ม", flags=re.I)
    data = fill_xlsx(base64.b64decode(pump["b64"]), pump, assign)
    return data, f"{name} (จัดรถแล้ว).xlsx"
