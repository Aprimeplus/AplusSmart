"""เพิ่มคอลัมน์ commissions.brokerage_vat_option (VAT / CASH) ของค่านายหน้า ค่าเริ่มต้น VAT

    python migrations/migrate_add_brokerage_vat_option.py --dry-run   ทดสอบแล้ว rollback
    python migrations/migrate_add_brokerage_vat_option.py             ติดตั้ง (รันซ้ำได้)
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
            cur.execute("ALTER TABLE commissions ADD COLUMN IF NOT EXISTS brokerage_vat_option TEXT DEFAULT 'VAT'")
            cur.execute("SELECT brokerage_vat_option, count(*) FROM commissions GROUP BY 1")
            print("ค่าในคอลัมน์:", cur.fetchall())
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
