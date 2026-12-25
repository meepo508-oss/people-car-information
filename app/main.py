"""เว็บแอป Flask: หน้าเว็บ + API (แทน google.script.run เดิม)"""
import hmac
import os
import secrets
import traceback
from datetime import timedelta
from functools import wraps
from urllib.parse import quote

from flask import (Flask, Response, abort, jsonify, redirect, render_template, request, session,
                   url_for)

from . import config, dispatch, jobs, routecheck, service, sync, tms
from .service import AppError

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
app = Flask(__name__, template_folder=os.path.join(ROOT, "templates"), static_folder=os.path.join(ROOT, "static"))
app.secret_key = config.SECRET_KEY or "dev-only-change-me"
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax",
                  SESSION_COOKIE_SECURE=bool(os.environ.get("VERCEL")),
                  PERMANENT_SESSION_LIFETIME=timedelta(days=30))


# ===================== ล็อกอิน =====================
def current_user():
    return session.get("user")


def is_admin():
    return current_user() in config.admins()


def is_dash_only():
    """ผู้ใช้ที่เห็นแค่หน้าแดชบอร์ดรถ (ดูอย่างเดียว)"""
    return current_user() in config.dash_only_users()


def login_required(fn):
    @wraps(fn)
    def wrap(*a, **kw):
        if not current_user() or current_user() not in config.users():
            if request.path.startswith("/api/"):
                return jsonify(ok=False, error="กรุณาเข้าสู่ระบบใหม่", login=True), 401
            return redirect(url_for("login", next=request.path))
        return fn(*a, **kw)
    return wrap


def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_urlsafe(16)
    return session["csrf"]


def check_csrf():
    sent = request.form.get("csrf") or request.headers.get("X-CSRF", "")
    if not sent or not hmac.compare_digest(sent, session.get("csrf", "")):
        abort(400, "CSRF")


app.jinja_env.globals["csrf_token"] = csrf_token


@app.route("/login", methods=["GET", "POST"])
def login():
    err = ""
    if request.method == "POST":
        pw = request.form.get("password", "")
        users = config.users()
        name = config.find_user(request.form.get("user", ""), users)   # ตัวเล็ก/ใหญ่ เว้นวรรคเกิน ไม่เป็นไร
        if not users:
            err = "ยังไม่ได้ตั้งค่าผู้ใช้ (APP_USERS)"
        elif name and hmac.compare_digest(users[name].encode(), pw.encode()):
            session.clear()
            session.permanent = True
            session["user"] = name
            nxt = request.args.get("next", "/")
            return redirect(nxt if nxt.startswith("/") and not nxt.startswith("//") else "/")
        else:
            err = "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง"
    return render_template("login.html", error=err)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ===================== หน้าเว็บ =====================
@app.route("/")
@login_required
def index():
    return render_template("index.html", user=current_user(), admin=is_admin(), dash_only=is_dash_only(),
                           tms=tms.allowed(current_user()) and not is_dash_only(), holidays=config.HOLIDAYS)


# ===================== API (เดิมคือ google.script.run) =====================
def _u():
    return current_user()


API = {
    "getBootstrap": lambda a=None, v=None: service.get_bootstrap(_u(), a or "", v or ""),
    "getAttendance": lambda d: service.get_attendance(d),
    "getVehicleLog": lambda d: service.get_vehicle_log(d),
    "saveAttendance": lambda d, e: service.save_attendance(_u(), d, e),
    "saveAttendanceMulti": lambda e: service.save_attendance_multi(_u(), e),
    "saveVehicleLog": lambda d, e: service.save_vehicle_log(_u(), d, e),
    "saveVehicleLogMulti": lambda e: service.save_vehicle_log_multi(_u(), e),
    "getLogRange": lambda k, f, t, key=None: service.get_log_range(k, f, t, key),
    "getAttMonth": lambda f, t: service.get_att_month(f, t),
    "getVehMonth": lambda f, t: service.get_veh_month(f, t),
    "getDashboard": lambda f, t: service.get_dashboard(f, t),
    # ผู้ใช้ดูแดชบอร์ดอย่างเดียว เห็นเฉพาะการแก้สถานะรถ (ไม่เห็นข้อมูลคน)
    "getChanges": lambda since=None: service.get_changes(since or "", ("veh",) if is_dash_only() else ("veh", "att")),
    "getHistory": lambda k, f, t, key=None: service.get_history(k, f, t, key or ""),
    "saveRatioTargets": lambda t: service.save_ratio_targets(_u(), t),
    "updateMasterRow": lambda k, r, key, ch, lay=None: service.update_master_row(_u(), k, r, key, ch, lay),
    "addMasterRow": lambda k, top, v, lay=None: service.add_master_row(_u(), k, top, v, lay),
    "sortMaster": lambda k, keys=None, lay=None, c=None, d=1: sync.sort_master(_u(), k, keys, lay, c, d),
    "deleteMasterRow": lambda k, r, key, info=None: _admin_only(service.delete_master_row, _u(), k, r, key, info),
    "deleteAssignVehicle": lambda v, keys: _admin_only(service.delete_assign_vehicle, _u(), v, keys),
    "assignDriver": lambda r, key, name: service.assign_driver(_u(), r, key, name),
    "getSyncStatus": lambda: service.sync_status(),
    "previewJobFiles": lambda files, d=None: jobs.preview(files, d or ""),
    "saveJobUpload": lambda files, d, vk, pk: jobs.save(_u(), files, d or "", vk, pk),
    # ย้ายงานจากไฟล์ที่ลงผิดวัน (ผู้ดูแลเท่านั้น, dry=true ดูผลก่อน)
    "moveUploadDate": lambda src, dst, pre, kinds=None, dry=True: _admin_only(
        jobs.move_upload_date, _u(), src, dst, pre, kinds or ["v"], dry is not False),
    "getStations": lambda: routecheck.get_stations(_u()),
    "reloadStations": lambda: routecheck.reload_stations(_u()),
    # แท็บ TMS (เฉพาะยูสใน TMS_USERS ตรวจสิทธิ์ใน tms.*)
    "tmsState": lambda: tms.state(_u()),
    "tmsReloadRef": lambda: tms.reload_ref(_u()),
    "tmsStdAck": lambda: tms.std_ack(_u()),
    "tmsUpload": lambda files: tms.upload_files(_u(), files),
    "tmsBuild": lambda kind, d="", rnd="", hm="", ov=None, merge=False: tms.build(_u(), kind, d, rnd, hm, ov or {}, merge=merge is True),
    # เมนูจัดรถ (เฉพาะยูสใน TMS_USERS ตรวจสิทธิ์ใน dispatch.*)
    "dspState": lambda: dispatch.state(_u()),
    "dspUploadPump": lambda name, data: dispatch.upload_pump(_u(), name, data),
    "dspUploadKm": lambda name, rows, names=None: dispatch.upload_km(_u(), name, rows, names),
    "dspBuild": lambda kms=None, assign=None, opts=None: dispatch.build(_u(), kms, assign, opts),
}


# ผู้ใช้ที่เห็นแค่หน้าแดชบอร์ดรถ เรียกได้แค่คำสั่งเหล่านี้ (ดู + แก้สถานะรถในตารางรายวัน) และไม่ได้รับข้อมูลคน
DASH_ONLY_API = {"getBootstrap", "getDashboard", "getSyncStatus", "saveVehicleLogMulti", "getHistory", "getChanges"}


def _dash_only_view(fn, res):
    if fn == "getBootstrap":
        res["people"] = {**res["people"], "rows": []}
        res["assign"] = {**res["assign"], "rows": []}
        res["day"]["att"]["saved"] = {}
        res["removed"] = []
        res["sortPrev"] = {}
        res["dashOnly"] = True
    elif fn == "getDashboard":
        res["attendance"] = []
    return res


def _admin_only(fn, *a):
    if not is_admin():
        raise service.AppError("เฉพาะผู้ดูแลเท่านั้นที่ลบข้อมูลได้")
    return fn(*a)


@app.post("/api/call/<fn>")
@login_required
def api_call(fn):
    if fn not in API:
        return jsonify(ok=False, error="ไม่รู้จักคำสั่ง: " + fn), 404
    dash_only = is_dash_only()
    if dash_only and fn not in DASH_ONLY_API:
        return jsonify(ok=False, error="บัญชีนี้ดูได้แค่หน้าแดชบอร์ดรถ"), 403
    if not request.is_json:
        return jsonify(ok=False, error="ต้องส่งเป็น JSON"), 400
    args = request.get_json(silent=True) or []
    if not isinstance(args, list):
        return jsonify(ok=False, error="รูปแบบข้อมูลไม่ถูกต้อง"), 400
    if dash_only and fn == "getHistory" and (args[:1] or [""])[0] != "veh":
        return jsonify(ok=False, error="บัญชีนี้ดูได้แค่หน้าแดชบอร์ดรถ"), 403
    try:
        res = API[fn](*args)
        return jsonify(ok=True, result=_dash_only_view(fn, res) if dash_only else res)
    except AppError as e:
        return jsonify(ok=False, error=str(e)), 400
    except TypeError as e:
        traceback.print_exc()
        return jsonify(ok=False, error="ข้อมูลที่ส่งมาไม่ครบ: " + str(e)), 400
    except Exception as e:  # noqa: BLE001
        traceback.print_exc()
        return jsonify(ok=False, error="เกิดข้อผิดพลาดที่เซิร์ฟเวอร์: " + str(e)), 500


@app.post("/api/sync")
@login_required
def api_sync():
    """เบราว์เซอร์เรียกหลังบันทึก เพื่อส่งการเปลี่ยนแปลงไปชีต (ไม่ทำให้การบันทึกช้า)"""
    try:
        r = sync.flush(time_budget=25)
    except Exception as e:  # noqa: BLE001
        traceback.print_exc()
        r = {"ok": False, "error": str(e)}
    if r.get("ok") and not r.get("busy"):
        try:   # มีคนแก้รายชื่อคน/รถในชีตโดยตรง -> ดึงเข้าเว็บให้เอง (ทุก 10 นาทีอย่างมาก)
            r["masters"] = sync.pull_masters_if_stale()
        except Exception as e:  # noqa: BLE001
            traceback.print_exc()
            r["masters"] = {"pulled": False, "changed": False, "error": str(e)}
    r["status"] = service.sync_status()
    return jsonify(r)


@app.get("/api/cron/sync")
def api_cron_sync():
    """Vercel Cron เรียกเป็นรอบๆ เพื่อส่งรายการที่ค้าง"""
    secret = os.environ.get("CRON_SECRET", "")
    if not secret or not hmac.compare_digest(request.headers.get("Authorization", ""), "Bearer " + secret):
        abort(401)
    try:   # ถึงวันที่มีผลของพนักงานที่ลบไว้ล่วงหน้า -> เอาชื่อออกจากช่อง พขร.ประจำรถ (แล้วส่งไปชีตในรอบเดียวกัน)
        service.apply_due_departures()
    except Exception:  # noqa: BLE001
        traceback.print_exc()
    r = sync.flush(time_budget=40)
    if r.get("ok") and not r.get("busy"):
        try:   # ชีตข้อมูลคน/ข้อมูลรถไม่มีสูตร: เติมค่าให้ตรงกับหน้า พขร.ประจำรถ (กรณีแก้ในชีตโดยตรง)
            r["derived"] = sync.refresh_and_import()
        except Exception as e:  # noqa: BLE001
            traceback.print_exc()
            r["derived_error"] = str(e)
    return jsonify(r)


@app.get("/api/export.xlsx")
@login_required
def export_xlsx():
    if is_dash_only():
        abort(403)
    from .excel import build_xlsx
    frm = request.args.get("from") or service.today_()[:8] + "01"
    to = request.args.get("to") or service.today_()
    try:
        data = build_xlsx(frm, to)
    except AppError as e:
        return Response(str(e), status=400, mimetype="text/plain")
    name = f"people-car_{frm}_{to}.xlsx"
    return Response(data, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{name}"'})


@app.post("/api/table.xlsx")
@login_required
def table_xlsx():
    """ดาวน์โหลดตารางข้อมูลคน / ข้อมูลรถ ตามที่กรองไว้บนหน้าเว็บ"""
    if is_dash_only():
        abort(403)
    from .excel import build_table_xlsx
    j = request.get_json(silent=True)
    if not isinstance(j, dict):
        return Response("ต้องส่งเป็น JSON", status=400, mimetype="text/plain")
    try:
        data = build_table_xlsx(j.get("title"), j.get("heads"), j.get("rows"), j.get("marks"), j.get("freeze") or 0,
                                j.get("fills"), j.get("bold"), j.get("center"))
    except AppError as e:
        return Response(str(e), status=400, mimetype="text/plain")
    return Response(data, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": 'attachment; filename="table.xlsx"'})


def _xlsx_response(data, name):
    return Response(data, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": tms.disposition(name), "X-File-Name": quote(name)})


@app.post("/api/tms.xlsx")
@login_required
def tms_xlsx():
    """แท็บ TMS: ไฟล์ Template 27 คอลัมน์ (yyyy-MM-dd_งานขนส่ง..._รอบN.xlsx) จากแถวที่เลือกบนหน้าเว็บ"""
    if is_dash_only() or not tms.allowed(current_user()):
        abort(403)
    j = request.get_json(silent=True)
    if not isinstance(j, dict):
        return Response("ต้องส่งเป็น JSON", status=400, mimetype="text/plain")
    try:
        data, name = tms.template_xlsx(j.get("kind"), j.get("date"), j.get("round"), j.get("rows"))
    except AppError as e:
        return Response(str(e), status=400, mimetype="text/plain")
    return _xlsx_response(data, name)


@app.post("/api/dispatch.xlsx")
@login_required
def dispatch_xlsx():
    """เมนูจัดรถ: ตารางปั๊มไฟล์เดิม (สูตรครบ) ที่ใส่เบอร์รถแล้ว"""
    if is_dash_only() or not tms.allowed(current_user()):
        abort(403)
    j = request.get_json(silent=True)
    if not isinstance(j, dict):
        return Response("ต้องส่งเป็น JSON", status=400, mimetype="text/plain")
    try:
        data, name = dispatch.export(current_user(), j.get("assign"), j.get("at"))
    except AppError as e:
        return Response(str(e), status=400, mimetype="text/plain")
    return _xlsx_response(data, name)


@app.post("/api/tms-depot.xlsx")
@login_required
def tms_depot_xlsx():
    """แท็บ TMS: ไฟล์ Depot_dd-MM-yyyy_HH-mm.xlsx (10 คอลัมน์ ข้อความ) สำหรับนำเข้า TMS"""
    if is_dash_only() or not tms.allowed(current_user()):
        abort(403)
    j = request.get_json(silent=True)
    if not isinstance(j, dict):
        return Response("ต้องส่งเป็น JSON", status=400, mimetype="text/plain")
    try:
        data, name = tms.depot_xlsx(j.get("rows"))
    except AppError as e:
        return Response(str(e), status=400, mimetype="text/plain")
    return _xlsx_response(data, name)


# ===================== หน้าผู้ดูแล =====================
@app.route("/admin", methods=["GET", "POST"])
@login_required
def admin():
    if not is_admin():
        abort(403)
    msg, err, grid_res = "", "", None
    gf, gt = request.form.get("gfrom", "2026-09-01"), request.form.get("gto", "")
    if request.method == "POST":
        check_csrf()
        act = request.form.get("act")
        try:
            if act in ("grid_preview", "grid_import"):
                from . import grid
                grid_res = grid.import_grid(current_user(), gf, gt, apply=act == "grid_import")
                if grid_res["applied"]:
                    r = sync.flush(time_budget=30)
                    left = db_pending()
                    msg = f"นำเข้าประวัติแล้ว {grid_res['new']} รายการ" + (
                        f" · ส่งไปชีตบันทึกสถานะรถยังไม่ครบ เหลือ {left} งาน (กด \"ส่งไปชีตตอนนี้\" ด้านบน)" if left
                        else " · ส่งไปชีตบันทึกสถานะรถครบแล้ว")
                    err = r.get("error", "")
            elif act == "grid_push":
                from . import grid
                r = grid.push_grid(gf, gt)
                msg = (f"ส่งสถานะรถ {gf} ถึง {gt} ลงตารางรายวันแล้ว: เขียน {r['written']} ช่อง · "
                       f"ตรงกันอยู่แล้ว {r['same']} ช่อง") + (f" · ไม่มีคำที่ตรงในดรอปดาวน์ {r['noopt']} ช่อง" if r["noopt"] else "") + (
                       f" · ยังไม่มีคอลัมน์ของวันที่ {', '.join(r['nocol'][:5])}{' ...' if len(r['nocol']) > 5 else ''}"
                       if r["nocol"] else "")
            elif act in ("reload_masters", "reload_vehicles"):
                c = sync.reload_masters()
                msg = "ดึงรายชื่อจากชีตใหม่แล้ว: คน {people} คน · รถ {vehicles} คัน · พขร.ประจำรถ {assign} ช่อง".format(**c)
            elif act == "import":
                c = sync.import_all(force=request.form.get("force") == "1")
                msg = ("ดึงข้อมูลจากชีตแล้ว: คน {people}, รถ {vehicles}, บันทึกวันทำงาน {attendance}, "
                       "บันทึกสถานะรถ {vehicle_log}, เป้า ratio {ratio}, ประวัติแก้ไข {audit}").format(**c)
            elif act == "sync":
                r = sync.flush(time_budget=50)
                msg = f"ส่งไปชีตแล้ว {r['done']} รายการ" + (" (มีงานอื่นกำลังส่งอยู่ ลองใหม่อีกครั้ง)" if r.get("busy") else "")
                err = r.get("error", "")
            elif act in ("derived", "derived_convert"):
                conv = act == "derived_convert"
                r = sync.refresh_and_import(convert=conv)
                msg = (f"เปลี่ยนสูตรเป็นค่าแล้ว {r['formulas']} สูตร (สำรองสูตรเดิมไว้ในชีต \"{sync.FORMULA_BACKUP_SHEET}\") · " if conv else "") + \
                    f"อัปเดตค่า เบอร์รถ/พขร./ประเภทรถ/หัวหน้างาน/จำนวนคน {r['written']} ช่อง" + \
                    (f" · ยังเป็นสูตรอยู่ (ไม่แตะ): {', '.join(r['skipped'])}" if r["skipped"] else "")
            elif act == "skip":
                msg = "ข้ามรายการแรกแล้ว" if sync.skip_first() else "ไม่มีรายการค้าง"
        except Exception as e:  # noqa: BLE001
            traceback.print_exc()
            err = str(e)
    from . import db
    if not gt:
        first = db.one("select min(date) as d from vehicle_log where by not like %s", ("%" + "นำเข้าจากตารางรายวัน" + "%",))
        gt = _day_before(first["d"]) if first and first["d"] else service.now_()[:10]
    pending = db.query("select id, op, created_at, tries, last_error from sync_queue where done_at is null "
                       "order by id limit 50")
    return render_template("admin.html", user=current_user(), status=service.sync_status(), pending=pending,
                           msg=msg, err=err, sheets_on=config.sheets_enabled(),
                           sheet_url="https://docs.google.com/spreadsheets/d/" + config.SPREADSHEET_ID,
                           sa_email=config.service_account_email(), grid=grid_res, gfrom=gf, gto=gt,
                           accounts=config.user_list())


def db_pending():
    from . import db
    return db.one("select count(*) as n from sync_queue where done_at is null")["n"]


def _day_before(d):
    from datetime import date, timedelta
    return (date.fromisoformat(d) - timedelta(days=1)).isoformat()


@app.get("/healthz")
def healthz():
    return jsonify(ok=True)
