"""เพิ่มคอลัมน์ commissions.so_product_type (ประเภทสินค้าที่เซลส์เลือกในหน้าสร้าง SO) — รันซ้ำได้

    python migrations/migrate_add_so_product_type.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_so_product_type.py             ติดตั้ง
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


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
            cur.execute("ALTER TABLE commissions ADD COLUMN IF NOT EXISTS so_product_type TEXT")
            cur.execute("SELECT data_type FROM information_schema.columns WHERE table_schema = 'public' "
                        "AND table_name = 'commissions' AND column_name = 'so_product_type'")
            print("คอลัมน์ so_product_type:", cur.fetchone())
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
