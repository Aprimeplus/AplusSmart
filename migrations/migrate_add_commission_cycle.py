"""สร้างตาราง commission_cycle และใส่รอบปี 2569–2570 (DEV-SPEC-RISK-6911-001 หัวข้อ 3.1)

    python migrations/migrate_add_commission_cycle.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_commission_cycle.py             ติดตั้ง (รันซ้ำได้ ไม่ทับค่าที่แก้ไว้)
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import commission_cycle as cc

CREATE_SQL = """
CREATE TABLE IF NOT EXISTS commission_cycle (
    cycle_key      VARCHAR(10) PRIMARY KEY,                 -- 2569-11, 2569-X, 2570-01
    name_th        VARCHAR(50) NOT NULL,
    start_date     DATE NOT NULL,
    end_date       DATE NOT NULL,
    cycle_type     VARCHAR(10) NOT NULL DEFAULT 'NORMAL' CHECK (cycle_type IN ('NORMAL', 'SPECIAL')),
    map_to_cycle   VARCHAR(10),                             -- SPECIAL -> รอบปลายทาง
    company_target NUMERIC(14,2) CHECK (company_target >= 0),   -- ค่าสินค้าก่อน VAT
    is_locked      BOOLEAN NOT NULL DEFAULT FALSE,          -- ปิดรอบแล้ว ห้ามแก้
    updated_by     TEXT,
    updated_at     TIMESTAMP,
    CHECK (start_date <= end_date),
    EXCLUDE USING gist (daterange(start_date, end_date, '[]') WITH &&)   -- ช่วงรอบห้ามซ้อนกัน
);
"""


def main():
    from main_app import AppContainer
    for name in dir(AppContainer):
        if 'auto_submit' in name or 'overdue' in name:
            setattr(AppContainer, name, lambda *a, **k: None)

    dry = '--dry-run' in sys.argv
    app = AppContainer()
    conn = app.get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("SET LOCAL lock_timeout = '3s'")
            cur.execute(CREATE_SQL)
            added = 0
            for c in cc.default_cycles():
                cur.execute(
                    "INSERT INTO commission_cycle (cycle_key, name_th, start_date, end_date, cycle_type, map_to_cycle, "
                    "company_target, updated_by, updated_at) VALUES (%s,%s,%s,%s,%s,%s,%s,'migration',NOW()) "
                    "ON CONFLICT (cycle_key) DO NOTHING",
                    (c['cycle_key'], c['name_th'], c['start_date'], c['end_date'], c['cycle_type'],
                     c['map_to_cycle'], c['company_target']))
                added += cur.rowcount
            cur.execute("SELECT count(*), min(start_date), max(end_date), sum(end_date - start_date + 1) "
                        "FROM commission_cycle")
            n, first, last, days = cur.fetchone()
            print(f"เพิ่ม {added} รอบ · ทั้งหมด {n} รอบ · {first} ถึง {last} · รวม {days} วัน")
            assert days == (last - first).days + 1, "มีวันตกหล่นระหว่างรอบ"
        if dry:
            conn.rollback()
            print("DRY RUN: rollback แล้ว")
        else:
            conn.commit()
            print("ติดตั้งแล้ว")
    except Exception:
        conn.rollback()
        raise
    finally:
        app.release_connection(conn)


if __name__ == '__main__':
    main()
