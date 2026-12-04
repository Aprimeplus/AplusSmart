"""ตารางประวัติการเลื่อนวันส่งลูกค้าของ SO — รันซ้ำได้

    python migrations/migrate_add_so_delivery_log.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_so_delivery_log.py             ติดตั้ง
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

STATEMENTS = (
    """CREATE TABLE IF NOT EXISTS so_delivery_log (
        id SERIAL PRIMARY KEY,
        so_number TEXT NOT NULL,
        old_date DATE,
        new_date DATE,
        old_time TEXT,
        new_time TEXT,
        reason TEXT,
        changed_by TEXT,
        changed_at TIMESTAMP NOT NULL DEFAULT NOW()
    )""",
    "CREATE INDEX IF NOT EXISTS so_delivery_log_so ON so_delivery_log (so_number)",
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
            cur.execute("SELECT count(*) FROM information_schema.columns WHERE table_name = 'so_delivery_log'")
            print("so_delivery_log คอลัมน์:", cur.fetchone()[0])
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
