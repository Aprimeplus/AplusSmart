"""สร้างตาราง pu_wait_sla (SLA งานรอจัดซื้อรับงาน) และใส่ค่าเริ่มต้น — รันซ้ำได้ ไม่ทับค่าที่แก้ไว้

    python migrations/migrate_add_pu_wait_sla.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_pu_wait_sla.py             ติดตั้ง
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pu_wait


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
            cur.execute(pu_wait.CREATE_SQL)
            for t, d in pu_wait.DEFAULT_SLA.items():
                cur.execute(f"INSERT INTO {pu_wait.TABLE} (order_type, sla_days, updated_by, updated_at) "
                            f"VALUES (%s, %s, 'migration', NOW()) ON CONFLICT (order_type) DO NOTHING", (t, d))
            cur.execute(f"SELECT order_type, sla_days FROM {pu_wait.TABLE} ORDER BY order_type")
            print("ค่า SLA:", cur.fetchall())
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
