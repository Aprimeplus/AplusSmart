"""เพิ่มคอลัมน์ "A วันที่ลูกค้าต้องการ" ใน commissions (Delivery Promise) — รันซ้ำได้

    python migrations/migrate_add_so_requested_date.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_so_requested_date.py             ติดตั้ง

requested_flex_days: 0 = ต้องตรงวัน ; n = เลื่อนได้ไม่เกิน n วัน ; NULL = SO เก่าที่ยังไม่ได้กรอก
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

COLUMNS = (("requested_date", "DATE"), ("requested_time", "TEXT"), ("requested_flex_days", "INTEGER"))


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
            for column, kind in COLUMNS:
                cur.execute(f"ALTER TABLE commissions ADD COLUMN IF NOT EXISTS {column} {kind}")
            cur.execute("SELECT column_name, data_type FROM information_schema.columns WHERE table_schema = 'public' "
                        "AND table_name = 'commissions' AND column_name LIKE 'requested%%' ORDER BY column_name", ())
            print("คอลัมน์:", cur.fetchall())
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


if __name__ == "__main__":
    main()
