"""so_status_log — ประวัติการเปลี่ยนสถานะ SO (DEV-SPEC-RISK-6911-001 เฟส 1)

บันทึกด้วย trigger ใน database จึงเก็บได้จากทุกเครื่อง (รวมเครื่องที่ยังใช้โปรแกรมเวอร์ชันเก่าและการแก้ DB ตรงๆ)
เก็บทุกครั้งที่ SO ถูกสร้าง หรือ status / user_key (ผู้รับงาน) / is_active เปลี่ยน
ถ้าการบันทึกประวัติพลาด จะไม่ทำให้การบันทึก SO ของผู้ใช้พัง (ออกเป็น WARNING เฉยๆ)

ข้อจำกัด: ทุกเครื่องต่อ DB ด้วยผู้ใช้เดียวกัน จึงรู้แค่ IP เครื่อง (client_ip) ไม่รู้ชื่อคนที่กด

วิธีใช้ (รันจากโฟลเดอร์โปรเจกต์):
    python migrations/migrate_add_so_status_log.py --dry-run     ทดสอบแล้ว rollback ทั้งหมด
    python migrations/migrate_add_so_status_log.py               ติดตั้ง
    python migrations/migrate_add_so_status_log.py --uninstall   ถอน trigger (เก็บตารางและข้อมูลไว้)
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

INSTALL_SQL = """
CREATE TABLE IF NOT EXISTS so_status_log (
    id             BIGSERIAL PRIMARY KEY,
    commission_id  INTEGER     NOT NULL,
    so_number      TEXT,
    event          TEXT        NOT NULL,            -- CREATE / CHANGE
    old_status     TEXT,
    new_status     TEXT,
    old_user_key   TEXT,                            -- ผู้รับงาน (จัดซื้อ) ก่อน/หลัง
    new_user_key   TEXT,
    old_is_active  INTEGER,
    new_is_active  INTEGER,
    changed_at     TIMESTAMP   NOT NULL DEFAULT (clock_timestamp() AT TIME ZONE 'Asia/Bangkok'),
    client_ip      INET        DEFAULT inet_client_addr()
);
CREATE INDEX IF NOT EXISTS idx_so_status_log_so ON so_status_log (so_number, changed_at);
CREATE INDEX IF NOT EXISTS idx_so_status_log_at ON so_status_log (changed_at);

CREATE OR REPLACE FUNCTION log_so_status_change() RETURNS trigger AS $$
BEGIN
    BEGIN
        IF TG_OP = 'INSERT' THEN
            INSERT INTO so_status_log (commission_id, so_number, event, new_status, new_user_key, new_is_active)
            VALUES (NEW.id, NEW.so_number, 'CREATE', NEW.status, NEW.user_key, NEW.is_active);
        ELSIF OLD.status    IS DISTINCT FROM NEW.status
           OR OLD.user_key  IS DISTINCT FROM NEW.user_key
           OR OLD.is_active IS DISTINCT FROM NEW.is_active THEN
            INSERT INTO so_status_log (commission_id, so_number, event, old_status, new_status,
                                       old_user_key, new_user_key, old_is_active, new_is_active)
            VALUES (NEW.id, NEW.so_number, 'CHANGE', OLD.status, NEW.status,
                    OLD.user_key, NEW.user_key, OLD.is_active, NEW.is_active);
        END IF;
    EXCEPTION WHEN OTHERS THEN
        RAISE WARNING 'so_status_log failed for commission %: %', NEW.id, SQLERRM;
    END;
    RETURN NULL;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_so_status_log ON commissions;
CREATE TRIGGER trg_so_status_log AFTER INSERT OR UPDATE ON commissions
    FOR EACH ROW EXECUTE FUNCTION log_so_status_change();
"""

UNINSTALL_SQL = """
DROP TRIGGER IF EXISTS trg_so_status_log ON commissions;
DROP FUNCTION IF EXISTS log_so_status_change();
"""


def _rows(cur, commission_id):
    cur.execute("SELECT event, old_status, new_status, old_user_key, new_user_key, client_ip IS NOT NULL "
                "FROM so_status_log WHERE commission_id = %s ORDER BY id", (commission_id,))
    return cur.fetchall()


def _dry_run_checks(cur):
    """ทดสอบกับแถวจริง 1 แถว ภายใน transaction ที่จะ rollback"""
    cur.execute("SELECT id, status FROM commissions WHERE is_active = 1 AND status = 'Pending PU' "
                "ORDER BY id DESC LIMIT 1 FOR UPDATE")
    cid, status = cur.fetchone()

    cur.execute("UPDATE commissions SET status = %s WHERE id = %s", (status, cid))
    assert _rows(cur, cid) == [], "ค่าไม่เปลี่ยนต้องไม่บันทึก"
    print("ผ่าน: อัปเดตค่าเดิม ไม่บันทึก")

    cur.execute("UPDATE commissions SET status = 'PO In Progress', user_key = 'TEST' WHERE id = %s", (cid,))
    got = _rows(cur, cid)
    assert len(got) == 1 and got[0][:3] == ('CHANGE', 'Pending PU', 'PO In Progress') and got[0][4] == 'TEST', got
    print("ผ่าน: เปลี่ยนสถานะ/ผู้รับงาน บันทึก 1 แถว", got[0])

    cur.execute("SAVEPOINT broken")
    cur.execute("ALTER TABLE so_status_log RENAME TO so_status_log_x")
    cur.execute("UPDATE commissions SET status = 'PO Sent' WHERE id = %s", (cid,))
    assert cur.rowcount == 1
    cur.execute("SELECT status FROM commissions WHERE id = %s", (cid,))
    assert cur.fetchone()[0] == 'PO Sent'
    print("ผ่าน: ตารางประวัติพัง การบันทึก SO ยังสำเร็จ")
    cur.execute("ROLLBACK TO SAVEPOINT broken")


def main():
    from main_app import AppContainer
    # สคริปต์นี้ต้องการแค่การเชื่อมต่อ DB — ปิดงานอัตโนมัติตอนเปิดโปรแกรม
    for name in dir(AppContainer):
        if 'auto_submit' in name or 'overdue' in name:
            setattr(AppContainer, name, lambda *a, **k: None)

    dry = '--dry-run' in sys.argv
    uninstall = '--uninstall' in sys.argv
    app = AppContainer()
    conn = app.get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("SET LOCAL lock_timeout = '3s'")   # ไม่ให้ค้างรอ lock จนบล็อกผู้ใช้
            cur.execute(UNINSTALL_SQL if uninstall else INSTALL_SQL)
            if dry and not uninstall:
                _dry_run_checks(cur)
        if dry:
            conn.rollback()
            print("DRY RUN: rollback แล้ว ไม่มีอะไรเปลี่ยนใน database")
        else:
            conn.commit()
            print("ถอน trigger แล้ว" if uninstall else "ติดตั้ง so_status_log แล้ว")
    except Exception:
        conn.rollback()
        raise
    finally:
        app.release_connection(conn)


if __name__ == '__main__':
    main()
