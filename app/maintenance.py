"""ดูแลพื้นที่ฐานข้อมูล Supabase (แผนฟรีได้ 500 MB) - ทำงานเองวันละครั้ง

- ลบประวัติคิวที่ส่งไปชีตเสร็จแล้วเกิน 30 วัน (ไม่ใช่ข้อมูลจริง)
- ถ้าบันทึกวันทำงาน + บันทึกสถานะรถ รวมกันเกิน LOG_ROW_CAP แถว (ใกล้เต็ม)
  จะลบ "วันที่เก่าที่สุด" ออกจากฐานข้อมูล จนเหลือประมาณ 90% ของเพดาน
  (ข้อมูลใน Google Sheet ไม่ถูกลบ ยังดูย้อนหลังในชีตได้)
- ประวัติแก้ไขข้อมูลเก็บไว้ไม่เกิน AUDIT_ROW_CAP แถวล่าสุด
"""
import json
import os

from . import db

# 1 แถวบันทึก ~190 ไบต์ (รวมดัชนี) -> 1.5 ล้านแถว ~ 290 MB  (เหลือที่ให้ส่วนอื่นของฐานข้อมูล)
LOG_ROW_CAP = int(os.environ.get("LOG_ROW_CAP", "1500000"))
AUDIT_ROW_CAP = int(os.environ.get("AUDIT_ROW_CAP", "200000"))
QUEUE_KEEP_DAYS = 30
DB_LIMIT_MB = 500          # แผนฟรีของ Supabase
ROW_BYTES = 190


def _claim_daily():
    """ให้ทำงานไม่เกินวันละครั้ง (กันหลายคนเรียกพร้อมกัน)"""
    r = db.one("""insert into app_meta (k, v) values ('housekeep_at', now()::text)
                  on conflict (k) do update set v = excluded.v
                  where app_meta.v::timestamptz < now() - interval '20 hours'
                  returning k""")
    return bool(r)


def housekeep(force=False):
    if not force and not _claim_daily():
        return None
    out = {"queue": 0, "logs": 0, "audit": 0, "cutoff": ""}
    out["queue"] = db.execute("delete from sync_queue where done_at is not null and done_at < now() - make_interval(days => %s)",
                              (QUEUE_KEEP_DAYS,))
    n = db.one("select (select count(*) from attendance) + (select count(*) from vehicle_log) as n")["n"]
    if n > LOG_ROW_CAP:
        need = n - int(LOG_ROW_CAP * 0.9)
        acc, cutoff = 0, ""
        for r in db.query("""select date, count(*) as c from (select date from attendance union all select date from vehicle_log) x
                             group by date order by date"""):
            acc += r["c"]
            cutoff = r["date"]
            if acc >= need:
                break
        with db.transaction():
            out["logs"] = db.execute("delete from attendance where date <= %s", (cutoff,)) + \
                db.execute("delete from vehicle_log where date <= %s", (cutoff,))
        out["cutoff"] = cutoff
    a = db.one("select count(*) as n from audit_log")["n"]
    if a > AUDIT_ROW_CAP:
        keep_from = db.one("select id from audit_log order by id desc offset %s limit 1", (int(AUDIT_ROW_CAP * 0.9),))
        if keep_from:
            out["audit"] = db.execute("delete from audit_log where id <= %s", (keep_from["id"],))
    if out["logs"] or out["audit"] or out["queue"]:
        db.execute("""insert into app_meta (k, v) values ('housekeep_last', %s)
                      on conflict (k) do update set v = excluded.v""",
                   (json.dumps({**out, "at": db.one("select to_char(now() at time zone 'Asia/Bangkok', 'YYYY-MM-DD HH24:MI') as t")["t"]},
                               ensure_ascii=False),))
    return out


def storage_status():
    """สำหรับหน้าผู้ดูแล: ขนาดฐานข้อมูล จำนวนแถว และคาดว่าจะเต็มเมื่อไร"""
    size = db.one("select pg_database_size(current_database()) as b")["b"]
    att = db.one("select count(*) as n, min(date) as first, max(date) as last from attendance")
    veh = db.one("select count(*) as n, min(date) as first, max(date) as last from vehicle_log")
    audit = db.one("select count(*) as n from audit_log")["n"]
    days = db.one("select count(distinct date) as d from attendance")["d"] or 0
    logs = att["n"] + veh["n"]
    per_day = logs / days if days else 0
    years_left = ((LOG_ROW_CAP - logs) / per_day / 365) if per_day else None
    last = db.one("select v from app_meta where k='housekeep_last'")
    return {
        "size_mb": round(size / 1024 / 1024, 1), "limit_mb": DB_LIMIT_MB,
        "pct": round(size * 100 / (DB_LIMIT_MB * 1024 * 1024), 1),
        "logs": logs, "cap": LOG_ROW_CAP, "cap_pct": round(logs * 100 / LOG_ROW_CAP, 1),
        "audit": audit, "first": min(x for x in (att["first"], veh["first"], "9999") if x),
        "years_left": round(years_left, 1) if years_left is not None else None,
        "last": json.loads(last["v"]) if last else None,
    }
