"""ตารางวันของ B/C และสถานะซัพ ของรายการสั่งผลิต (MT) ใน PO + ประวัติการเปลี่ยน — รันซ้ำได้

    python migrations/migrate_add_po_item_delivery.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_po_item_delivery.py             ติดตั้ง
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

STATEMENTS = (
    """CREATE TABLE IF NOT EXISTS po_item_delivery (
        id SERIAL PRIMARY KEY,
        po_id INTEGER NOT NULL,
        item_key TEXT NOT NULL,
        product_code TEXT,
        product_name TEXT,
        ready_date DATE,
        ready_time TEXT,
        pickup_date DATE,
        pickup_time TEXT,
        supplier_status TEXT,
        checked_at TIMESTAMP,
        checked_by TEXT,
        UNIQUE (po_id, item_key)
    )""",
    """CREATE TABLE IF NOT EXISTS po_item_delivery_log (
        id SERIAL PRIMARY KEY,
        po_id INTEGER NOT NULL,
        item_key TEXT NOT NULL,
        field TEXT NOT NULL,
        old_value TEXT,
        new_value TEXT,
        reason TEXT,
        changed_by TEXT,
        changed_at TIMESTAMP NOT NULL DEFAULT NOW()
    )""",
    "CREATE INDEX IF NOT EXISTS po_item_delivery_log_po ON po_item_delivery_log (po_id, item_key)",
)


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
            for statement in STATEMENTS:
                cur.execute(statement)
            cur.execute("SELECT table_name, count(*) FROM information_schema.columns "
                        "WHERE table_name LIKE 'po_item_delivery%%' GROUP BY 1 ORDER BY 1", ())
            print("ตาราง (จำนวนคอลัมน์):", cur.fetchall())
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
