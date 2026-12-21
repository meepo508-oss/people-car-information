"""เชื่อมต่อฐานข้อมูล Supabase (PostgreSQL) และสร้างตารางให้อัตโนมัติ"""
import threading

import psycopg
from psycopg.rows import dict_row

from . import config

SCHEMA = """
create table if not exists master_meta (
  kind text primary key,            -- 'people' | 'vehicles'
  sheet_name text not null default '',
  headers jsonb not null,
  col jsonb not null,               -- ตำแหน่งคอลัมน์ (นับจาก 1)
  card_from int not null,
  card_to int not null,
  last_col int not null,
  synced_at timestamptz default now()
);
alter table master_meta add column if not exists header_row int not null default 3;   -- แถวหัวตารางที่หาเจอตอนดึงล่าสุด
create table if not exists master_rows (
  kind text not null,
  row_no int not null,              -- เลขแถวในชีต
  key text not null,
  cells jsonb not null,             -- ค่าที่แสดงในแต่ละคอลัมน์
  formula_cols jsonb not null default '[]',
  primary key (kind, row_no)
);
create table if not exists attendance (
  date text not null, key text not null,
  name text not null default '', vno text not null default '',
  status text not null default '', note text not null default '',
  by text not null default '', at text not null default '',
  primary key (date, key)
);
create table if not exists vehicle_log (
  date text not null, key text not null,
  head text not null default '', status text not null default '', note text not null default '',
  tail text not null default '', tstatus text not null default '', tnote text not null default '',
  by text not null default '', at text not null default '',
  primary key (date, key)
);
-- ค่าก่อนบันทึกครั้งล่าสุด {"at": เวลาบันทึก, "v": [สถานะ, หมายเหตุ(, หาง, หมายเหตุหาง)]}
-- ให้แถบแจ้งเตือน "มีคนอื่นแก้ข้อมูล" บอกได้ว่า เดิม -> ใหม่ (Got 2026-12-18) · ใช้เฉพาะเมื่อ at ตรงกับแถว
-- เช็คก่อน: alter table ล็อกทั้งตารางทุกครั้งที่เซิร์ฟเวอร์เริ่ม แม้คอลัมน์มีอยู่แล้ว
do $$ begin
  if not exists (select 1 from information_schema.columns where table_schema = current_schema()
                 and table_name = 'attendance' and column_name = 'prev') then
    alter table attendance add column prev text;
  end if;
  if not exists (select 1 from information_schema.columns where table_schema = current_schema()
                 and table_name = 'vehicle_log' and column_name = 'prev') then
    alter table vehicle_log add column prev text;
  end if;
end $$;
create table if not exists ratio_targets (
  type text primary key,
  target double precision,
  by text not null default '', at text not null default '',
  ord serial
);
create table if not exists audit_log (
  id bigserial primary key,
  at text, by text, sheet text, row_no int, col text, header text, old text, new text
);
-- พนักงานที่ลบออก (เหตุผล ลาออก / ปลดออก / อื่นๆ) ส่งไปชีต "พนักงานที่ลบออก" ด้วย
create table if not exists people_removed (
  id bigserial primary key,
  at text, by text, code text, name text, vno text, reason text, note text, row_data text
);
-- Got 2026-12-18: ลบพนักงาน = เก็บแถวไว้ในชีต (kept) + วันที่มีผล (eff) · slot_done = เอาชื่อออกจากช่อง พขร.ประจำรถ แล้ว
do $$ begin
  if not exists (select 1 from information_schema.columns where table_schema = current_schema()
                 and table_name = 'people_removed' and column_name = 'eff') then
    alter table people_removed add column eff text not null default '';
    alter table people_removed add column slot_done boolean not null default true;
    alter table people_removed add column kept boolean not null default false;
  end if;
end $$;
-- ประวัติการแก้ไขรายช่อง: เก็บเฉพาะช่องที่ถูกแก้หลังบันทึกครั้งแรก
-- แก้ทุกครั้ง = เพิ่มบรรทัดใหม่ต่อท้าย (ตั้งแต่ 2026-12-12; ก่อนหน้านั้นคนเดิมแก้ซ้ำ = อัปเดตบรรทัดเดิม n+1)
create table if not exists edit_history (
  id bigserial primary key,
  kind text not null,               -- 'att' | 'veh'
  date text not null, key text not null,
  part text not null default '',    -- veh: 'h' หัว / 't' หาง, att: ''
  status text not null default '', note text not null default '',
  by text not null default '', at text not null default '',
  n int not null default 1
);
create index if not exists edit_history_cell on edit_history (kind, date, key);
-- หาว่ามีใครแก้อะไรหลังเวลาหนึ่ง (เตือนคนที่เปิดหน้าค้างไว้ getChanges)
create index if not exists edit_history_at on edit_history (at);
create index if not exists vehicle_log_at on vehicle_log (at);
create index if not exists attendance_at on attendance (at);
-- สถานี + พิกัด จากชีต STD. (แท็บ เช็คการพ่วง) ดึงใหม่ทั้งชุดเมื่อกดรีเฟรช
create table if not exists stations (
  seq int primary key, code text not null default '', name text not null default '',
  lat double precision not null, lng double precision not null
);
create table if not exists stations_meta (
  id int primary key, at text, by text, sheet text,
  bad jsonb not null default '[]', dupes jsonb not null default '[]'
);
-- งานจากไฟล์ที่อัพ (แท็บ อัพงานการทำงาน) ไว้รู้ว่าปลายทาง / สถานะไหนมาจากไฟล์ เมื่ออัพไฟล์ batch เดิมซ้ำจะแทนของเดิม
create table if not exists job_items (
  date text not null, jtype text not null, jround text not null default '',
  kind text not null,               -- 'v' รถ | 'p' คน
  key text not null,
  dests jsonb not null,             -- [[ลำดับปลายทาง, ปลายทาง], ...]
  by text not null default '', at text not null default '',
  primary key (date, jtype, jround, kind, key)
);
-- แท็บ TMS: ข้อมูลอ้างอิงจากชีต Planning ('ref') + ZOILE12 / ZOILE30 ที่อัพล่าสุด ('z12' / 'z30' แทนของเดิมทุกครั้ง)
create table if not exists tms_store (
  k text primary key, at text not null default '', by text not null default '',
  info jsonb not null default '{}', data jsonb not null
);
create table if not exists sync_queue (
  id bigserial primary key,
  op text not null,
  payload jsonb not null,
  created_at timestamptz not null default now(),
  tries int not null default 0,
  last_error text,
  done_at timestamptz
);
create index if not exists sync_queue_pending on sync_queue (id) where done_at is null;
create table if not exists sync_lock (
  id int primary key,
  until timestamptz not null
);
insert into sync_lock (id, until) values (1, now() - interval '1 minute') on conflict do nothing;
"""

_local = threading.local()
_schema_ready = False


def connect():
    if not config.DATABASE_URL:
        raise RuntimeError("ยังไม่ได้ตั้งค่า DATABASE_URL (ที่อยู่ฐานข้อมูล Supabase)")
    # prepare_threshold=None: จำเป็นเมื่อใช้ Supabase pooler (พอร์ต 6543)
    return psycopg.connect(config.DATABASE_URL, autocommit=True, row_factory=dict_row,
                           prepare_threshold=None, connect_timeout=10)


def conn():
    """1 การเชื่อมต่อต่อ 1 เธรด ใช้ซ้ำได้ระหว่างคำขอ"""
    global _schema_ready
    c = getattr(_local, "conn", None)
    if c is None or c.closed or c.broken:
        c = _local.conn = connect()
    if not _schema_ready:
        with c.cursor() as cur:
            cur.execute(SCHEMA)
        _schema_ready = True
    return c


def query(sql, params=None):
    with conn().cursor() as cur:
        cur.execute(sql, params)
        return cur.fetchall() if cur.description else []


def one(sql, params=None):
    rows = query(sql, params)
    return rows[0] if rows else None


def execute(sql, params=None):
    with conn().cursor() as cur:
        cur.execute(sql, params)
        return cur.rowcount


def transaction():
    return conn().transaction()
