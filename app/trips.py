"""งานที่ยังไม่จบ ก่อนจัดรถ (Got 2026-12-27 "ก่อนจัดงานให้ เข้ามาดูชีตนี้ด้วย"): ชีต "รายงานสถานะรถส่งสถานี" แท็บของเดือนนั้น เช่น 12-Dec-2026

1 แถว = 1 ปั๊ม / เวลาถึงลานจอด-เข้า-ออกโรงจ่าย อยู่แถวแรกของเที่ยว / เวลาเข้า-ออกสถานี อยู่ทุกแถว
ยังไม่มีเวลา = ยังไม่ถึงขั้นนั้น -> ประเมินว่าจะจบเที่ยวและกลับถึงฟลีตกี่โมง แล้วค่อยจัดงานต่อ
ชีตนี้บางเที่ยวไม่มีเวลาออกปั๊มสุดท้ายทั้งที่รถกลับมาแล้ว จึงเทียบกับพิกัดรถก่อนทุกครั้ง

ค่าเฉลี่ยที่ใช้ มาจากเที่ยวจริง 1,116 เที่ยว 11-26 ธ.ค. 2026 (ค่ากลาง): ถึงลานจอด -> ออกโรงจ่าย 2:10 ชม. / เข้า -> ออกโรงจ่าย 1 ชม.
/ อยู่ในปั๊ม 1 ชม. / ปั๊มถัดไป 30 นาที  ลองทำนายเวลาออกปั๊มสุดท้ายจากเวลาออกโรงจ่าย: คลาดจากจริงเฉลี่ย 2.8 ชม. ค่ากลาง 0:11 ชม.
"""
import re
from datetime import datetime, timedelta

from . import config, dispatch as D
from .sheets import Sheets, SheetsError
from .service import str_
from .tms import _fmt, _pdt, _t

MON = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
BACK_DAYS, MAX_DAYS = 4, 10              # อ่านย้อนหลังกี่วัน (เที่ยวไกลมากใช้ 2-3 วัน) / ถ้าไฟล์ KM เก่ากว่านั้น อ่านเพิ่มได้ถึงกี่วัน
H_YARD, H_LOAD, H_STOP, H_NEXT = 2.2, 1, 1, .5
STALE_H = 36                             # ชม.: ไม่มีเวลาสักช่องและเลยเวลาโหลดนานขนาดนี้ = ชีตไม่ได้ลง ไม่ใช่ยังไม่จบ
RETURN = .8                              # รถอยู่ใกล้ฟลีตกว่าปั๊มที่เหลือเกินเท่านี้ หลังส่งไปแล้ว = กำลังกลับ
COLS = {"day": "แผนงาน", "rnd": "รอบ", "load": "กำหนดถึงจุดโหลด", "plan": "กำหนดส่งงาน", "ref": "Ref.", "code": "PlantCode", "depot": "ปั๊มของคลัง", "org": "จุดโหลด",
        "vno": "เบอร์รถ", "yard": "เวลาถึงลานจอด", "enter": "เวลาเข้าโรงจ่าย", "out": "เวลาออกโรงจ่าย", "sin": "เวลาเข้าสถานี", "sout": "เวลาออกสถานี",
        "n1": "ชื่อ-สกุล1", "n2": "ชื่อ-สกุล2"}
MUST = ("day", "rnd", "load", "ref", "code", "vno", "yard", "enter", "out", "sin", "sout")
YARD_RE = re.compile(r"(ลานจอด)?\s*ขนส่งฟรีต|ลานจอด\s*(ไทยออยล์|คลัง)|โรงจ่าย|จุดดันน้ำมัน")


def when(v):
    """"26/12/2026 17:00" = วัน/เดือน/ปี / "12/27/26 3:05" (ปี 2 หลัก) = เดือน/วัน/ปี ตามที่ชีตเขียนจริง"""
    m = re.match(r"\s*(\d{1,2})/(\d{1,2})/(\d{4}|\d\d)(?:,?\s+(\d{1,2}):(\d\d))?", str_(v))
    if not m:
        return None
    a, b, y = int(m[1]), int(m[2]), int(m[3])
    try:
        return datetime(2000 + y, a, b, int(m[4] or 0), int(m[5] or 0)) if y < 100 else datetime(y, b, a, int(m[4] or 0), int(m[5] or 0))
    except ValueError:
        return None


def parse(rows, lo=""):
    """แถวในชีต (แถวแรก = หัว) -> [{v, day, rnd, ref, load, depot, org, yard, enter, out, who, st: [[ปั๊ม, เข้า, ออก, กำหนดส่ง]]}] ตั้งแต่วัน lo
    เที่ยวเดียวกันที่ลงซ้ำ (Ref. มี A นำหน้า) นับครั้งเดียว"""
    head = [re.sub(r"\s", "", str_(x)) for x in rows[0]] if rows else []
    col = {k: head.index(h) for k, h in COLS.items() if h in head}
    miss = [COLS[k] for k in MUST if k not in col]
    if miss:
        raise D.AppError("ชีตรายงานสถานะรถ ไม่มีหัวคอลัมน์ " + ", ".join(miss))
    col["name"] = col["code"] + 1            # หัวช่องชื่อปั๊มในชีตถูกพิมพ์ทับเป็นชื่อปั๊ม จึงหาจากช่องถัดจาก Plant Code
    out = {}
    for r in rows[1:]:
        g = lambda k: _t(r[col[k]]).strip() if k in col and col[k] < len(r) else ""  # noqa: E731,B023
        f = lambda k: _fmt(x) if (x := when(g(k))) else ""  # noqa: E731,B023
        day, v, ref = f("day")[:10], D._vno(g("vno")), re.sub(r"^A(?=\d)", "", g("ref"))
        if not day or not v or not ref or day < lo:
            continue
        x = out.setdefault((day, g("rnd"), ref, v), {"v": v, "day": day, "rnd": g("rnd"), "ref": ref, "load": f("load") or day + " 00:00", "depot": g("depot"), "org": g("org"),
                                                     "yard": "", "enter": "", "out": "", "who": [n for n in (g("n1"), g("n2")) if n and n != "-"], "st": []})
        for k in ("yard", "enter", "out"):
            x[k] = x[k] or f(k)
        s = next((s for s in x["st"] if s[0] == g("name")), None)
        if s:
            s[1], s[2] = s[1] or f("sin"), s[2] or f("sout")
        elif g("name"):
            x["st"].append([g("name"), f("sin"), f("sout"), f("plan")])
    return sorted(out.values(), key=lambda x: (x["day"], x["rnd"], x["load"], x["ref"]))


def tabs(titles, lo, hi):
    """ชื่อแท็บของเดือนที่ต้องอ่าน (01-Jan-2026) ตั้งแต่วัน lo ถึง hi"""
    want = dict.fromkeys(f"{int(x[5:7]):02d}-{MON[int(x[5:7]) - 1]}-{x[:4]}".lower() for x in (lo, hi))
    return [t for w in want for t in titles if re.sub(r"\s", "", t).lower() == w]


def read(d, last="", notes=None, sh=None):
    """เที่ยวในชีตตั้งแต่ 4 วันก่อนวันที่จัด (หรือตั้งแต่วันสุดท้ายในไฟล์ KM) ถึงวันที่จัด / อ่านไม่ได้ = None และเตือน"""
    ago = lambda n: (datetime.strptime(d, "%Y-%m-%d") - timedelta(days=n)).strftime("%Y-%m-%d")  # noqa: E731
    lo = max(ago(MAX_DAYS), min(ago(BACK_DAYS), last or ago(BACK_DAYS)))
    notes = [] if notes is None else notes
    try:
        sh = sh or Sheets(config.TRIP_SHEET_ID)
        names = tabs([s["properties"]["title"] for s in sh.meta()["sheets"]], lo, d)
        if not any(n[-4:] == d[:4] and int(n[:2]) == int(d[5:7]) for n in names):
            notes.append(f"ชีตรายงานสถานะรถยังไม่มีแท็บของเดือน {d[5:7]}/{d[:4]}")
        got = []
        for n in names:
            days = [when(r[0]) if r else None for r in sh.get(n, "A1:A20000")]      # ทั้งแท็บใหญ่มาก อ่านเฉพาะช่วงวันที่ใช้
            at = next((i for i, x in enumerate(days) if x and _fmt(x)[:10] >= lo), None)
            if at is not None:
                got += parse(sh.get(n, "A1:Z1") + sh.get(n, f"A{at + 1}:Z{len(days)}"), lo)
        return [x for x in got if x["day"] <= d]
    except SheetsError as e:
        s = str(e)
        notes.append("อ่านชีตรายงานสถานะรถส่งสถานีไม่ได้ จึงยังไม่ได้ดูว่างานวันก่อนจบหรือยัง — " +
                     (f"แชร์ชีตนั้นให้ {config.service_account_email() or 'บัญชีบริการของระบบ'} เป็นผู้มีสิทธิ์อ่าน แล้วกดจัดรถใหม่" if "(403)" in s or "(404)" in s else s[:200]))
    except D.AppError as e:
        notes.append(f"{e} จึงยังไม่ได้ดูว่างานวันก่อนจบหรือยัง")
    return None


def label(x):
    return f"{int(x['day'][8:])}/{int(x['day'][5:7])} รอบ {x['rnd']}"


def started(x):
    return bool(x["yard"] or x["enter"] or x["out"] or any(s[1] or s[2] for s in x["st"]))


def _far(x, km):
    return max((k for k in (km(x["org"], s[0]) for s in x["st"]) if k), default=None)


def _finish(x, p, now, free, km, at, nd, used):
    """เที่ยวนี้เหลืออะไร -> {stage, left: ปั๊มที่เหลือ, end: ออกปั๊มสุดท้าย, back: ถึงฟลีต, used} / จบแล้ว = None
    p = พิกัดรถ (None = ไม่มีหรือเก่า) / free = เวลาที่รถว่างจากเที่ยวก่อนหน้า (None = เป็นเที่ยวแรกที่ยังไม่จบ ใช้พิกัดตอนนี้ได้)"""
    st, H = x["st"], lambda h: timedelta(hours=h)
    if not st or st[-1][2]:
        return None
    load, seen = _pdt(x["load"]), [s for s in st if s[1] or s[2]]
    left = [s for s in st if not s[2]]
    here = D.name_key(p["loc"].split("/")[0]) if p and not free and "/" in p["loc"] else ""
    i = next((i for i, s in enumerate(left) if here and D.name_key(s[0]) == here), None)
    if i is not None:                            # พิกัดบอกว่ารถอยู่ที่ปั๊มนี้ = ปั๊มก่อนหน้าส่งแล้ว แม้ชีตยังไม่ลงเวลา
        left = left[i:]
    ks = [km(x["org"], s[0]) for s in left]
    far = _far(x, km)
    p = None if free else p
    home = bool(p and p["km"] <= D.HOME_KM)
    parked = home or bool(p and YARD_RE.match(p["loc"]))
    if not started(x) and now > load + H(STALE_H):
        return None
    if seen and p and i is None and (parked or all(ks) and p["km"] < RETURN * min(ks)):
        return None                              # ส่งไปแล้วอย่างน้อย 1 ปั๊ม และรถกลับถึงฟลีต/คลัง หรือใกล้ฟลีตกว่าปั๊มที่เหลือมาก = จบแล้ว ชีตยังไม่ลงเวลา
    run = lambda h, u: ((x := D.drive_on(h, *u))[0], x[1:]) if nd == 1 else (h, u)  # noqa: E731
    if x["out"] and not seen and i is None and parked and far:
        # ชีตไม่มีเวลาปั๊มเลย แต่รถกลับมาจอดหลังออกโรงจ่ายนานพอที่จะไป-กลับ = จบแล้ว / จอดตั้งแต่เพิ่งโหลดเสร็จ = ยังรอออกไปส่ง
        real = p.get("real") or {}
        stop = _pdt(real["since"]) if real.get("stop") and real.get("seen") else D._dmy(p.get("since", "")) if home else None
        if (stop or now) - _pdt(x["out"]) > H(2 * far / D.SPEED * RETURN + (0 if stop else len(st) * (H_STOP + H_NEXT))):
            return None
    away = bool(p and i is None and not parked and p["km"] > 15)
    # ชีตไม่มีเวลาเลย แต่เลยเวลาโหลดแล้วและรถอยู่นอกฟลีต = ออกไปแล้ว
    gone = bool(x["out"] or seen or i is not None or away and not started(x) and now > load + H(1))
    if gone:
        t = now
        k0 = ks[0] if ks[0] else far
        if i is not None or left[0][1]:          # อยู่ในปั๊มแล้ว
            stage, h = f"อยู่ที่ {left[0][0]}", 0
            real = (p or {}).get("real") or {}
            came = _pdt(left[0][1]) or real.get("stop") and _pdt(real.get("since")) or now
            t = max(now + H(.25), came + H(H_STOP)) - H(H_STOP)
        else:
            stage = (f"ส่งแล้ว {len(st) - len(left)} จาก {len(st)} ปั๊ม" if len(left) < len(st) else f"ออกโรงจ่าย {x['out'][-5:]} ยังไม่ถึงปั๊ม" if x["out"] else "ออกไปส่งแล้ว (ชีตยังไม่มีเวลา)")
            c = at(left[0][0])
            h = (D._line_km(p["at"], c) * D.ROAD_FACTOR if p and p.get("at") and c else abs(k0 - p["km"]) if p and k0 else k0 or 0) / D.SPEED
        plan = _pdt(left[0][3]) if left[0][3] else None
        w, used = run(max(h, .25) if h else 0, used)
        t += H(w)
        if home and plan and t < plan <= now + H(24):
            t = plan                             # โหลดแล้วจอดรอที่ฟลีต = ออกให้ถึงตามกำหนดส่ง
            stage = "โหลดแล้ว จอดรอที่ฟลีต"
    else:
        first = max(now, free + H(D.PREP)) if free else now
        if x["enter"]:
            stage, t = f"อยู่ในโรงจ่าย เข้า {x['enter'][-5:]}", max(now + H(.25), _pdt(x["enter"]) + H(H_LOAD))
        elif x["yard"]:
            stage, t = f"รอเข้าโรงจ่าย ถึงลานจอด {x['yard'][-5:]}", max(now + H(H_LOAD), _pdt(x["yard"]) + H(H_YARD))
        elif p and p.get("here"):
            stage, t = "อยู่ลานจอดจุดโหลดแล้ว", max(load, now) + H(H_YARD)
        else:
            stage, t = "ยังไม่ถึงจุดโหลด", max(load, first) + H(H_YARD)
        w, used = run((ks[0] or far or 0) / D.SPEED, used)
        t += H(w)
    end = t + H(len(left) * H_STOP + (len(left) - 1) * H_NEXT)
    if not far:                                  # ไม่รู้ กม. ของทุกปั๊ม: ใช้กำหนดส่งปั๊มสุดท้าย
        end = max(end, _pdt(left[-1][3]) + H(H_STOP)) if left[-1][3] else end
    w, used = run((ks[-1] or far or 0) / D.SPEED, used)
    return {"trip": label(x), "ref": x["ref"], "to": [s[0] for s in st], "stage": stage, "left": [s[0] for s in left],
            "end": _fmt(end.replace(second=0, microsecond=0)), "back": _fmt((end + H(w)).replace(second=0, microsecond=0)), "used": used[0], "bank": used[1]}


def unfinished(mine, p, now, km, at, nd):
    """เที่ยวก่อนหน้าของรถคันนี้ที่ยังไม่จบ (เรียงตามเวลา) -> [..] ตัวสุดท้าย = เวลาที่รถว่างจริง
    mine = เที่ยวของรถคันนี้ในชีตที่มาก่อนรอบที่กำลังจัด"""
    mine = sorted(mine, key=lambda x: (x["load"], x["ref"]))
    last = max((i for i, x in enumerate(mine) if started(x)), default=0)       # เที่ยวหลังเริ่มแล้ว = เที่ยวก่อนหน้านั้นจบแล้ว
    p = p if p and not p["old"] else None
    real = (p or {}).get("real") or {}
    out, free, used = [], None, (0, 0)           # used = (ชม. ที่ขับ, ชม. พักสะสม) ในรอบนี้
    if nd == 1 and real.get("long"):
        used = (real.get("used", 0), D.bank(real.get("bank", 0), max(0, D._hours(_pdt(real["since"]), now)) if real.get("stop") and real.get("since") else 0))
    for x in mine[last:]:
        r = _finish(x, p, now, free, km, at, nd, used)
        if r:
            out.append(r)
            free, used = _pdt(r["back"]), (r["used"], r["bank"])
    return out


def text(r):
    left = f" เหลือ {', '.join(r['left'])}" if r["left"] and len(r["left"]) < len(r["to"]) else ""
    t = lambda x: f"{x[-5:]} ({int(x[8:10])}/{int(x[5:7])})"  # noqa: E731
    return f"งาน {r['trip']} {'+'.join(r['to'])}: {r['stage']}{left} คาดว่าส่งเสร็จ {t(r['end'])} กลับถึงฟลีต {t(r['back'])}"


def same(x, keys):
    """เที่ยวในชีตกับเที่ยวในตารางปั๊มเป็นเที่ยวเดียวกันไหม (ปั๊มตรงกันทุกแห่ง)"""
    return bool(x["st"]) and {D.name_key(s[0]).removesuffix("1") for s in x["st"]} == keys
