"""ตารางวันส่งจริง (E) ที่เซลส์ยืนยัน — 1 SO ส่งครั้งเดียว ; ยกเลิกได้โดยเก็บแถวเดิมไว้ — รันซ้ำได้

    python migrations/migrate_add_so_delivered.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_so_delivered.py             ติดตั้ง
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

STATEMENTS = (
    """CREATE TABLE IF NOT EXISTS so_delivered (
        id SERIAL PRIMARY KEY,
        so_number TEXT NOT NULL,
        delivered_date DATE NOT NULL,
        confirmed_by TEXT,
        confirmed_at TIMESTAMP NOT NULL DEFAULT NOW(),
        cancelled_by TEXT,
        cancelled_at TIMESTAMP
    )""",
    "CREATE UNIQUE INDEX IF NOT EXISTS so_delivered_active ON so_delivered (so_number) WHERE cancelled_at IS NULL",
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
            cur.execute("SELECT count(*) FROM information_schema.columns WHERE table_name = 'so_delivered'")
            print("so_delivered คอลัมน์:", cur.fetchone()[0])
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
