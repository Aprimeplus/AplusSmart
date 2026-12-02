# po_approval.py
# อนุมัติ / ตีกลับ PO — ตรรกะกลางที่ใช้ร่วมกันทุกหน้าจอ (หน้าอนุมัติของ ผจก.จัดซื้อ, หน้าต่างรายละเอียด PO,
# และหน้ารายละเอียด SO จากกระดานงานจัดซื้อ) เพื่อให้ผลเหมือนกันทุกทาง: สถานะ PO, การส่ง SO ต่อให้ HR, แจ้งเตือน
#
# กติกา (ยกมาจากหน้าอนุมัติของ ผจก.จัดซื้อเดิม):
#   - ผจก.จัดซื้อ / HR อนุมัติได้เฉพาะ PO ที่รอ "Pending Mgr 1" ; กรรมการอนุมัติได้ทั้ง Pending Mgr 1 และ Pending Director
#   - PO ทุกใบของ SO อนุมัติครบ → SO เป็น "PO Sent" แล้วแจ้ง HR (ไม่ดันสถานะของ SO ที่อยู่ฝั่งเซลส์/HR ตรวจแล้ว/จ่ายแล้ว)
#   - ตีกลับ: PO เป็น Rejected พร้อมเหตุผล แจ้งผู้เปิด PO และบันทึก audit log
import json
from datetime import datetime

import psycopg2.extras

from post_verify_alerts import SALES_SIDE_STATUSES

OK, NOT_FOUND, NOT_ALLOWED = "ok", "not_found", "not_allowed"
APPROVER_ROLES = ("Purchasing Manager", "Director", "HR")


def can_approve(role):
    return role in APPROVER_ROLES


def approve_po(app, po_id, user_key, user_role):
    """อนุมัติ PO 1 ใบ → (ผล, ข้อความ, เลข SO) ; ผลเป็น OK / NOT_FOUND / NOT_ALLOWED"""
    if not can_approve(user_role):
        return NOT_ALLOWED, "ตำแหน่งของคุณไม่มีสิทธิ์อนุมัติ PO", None
    conn = app.get_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cur:
            cur.execute("SELECT so_number, approval_status, status FROM purchase_orders WHERE id = %s FOR UPDATE", (po_id,))
            po = cur.fetchone()
            if not po:
                conn.rollback()
                return NOT_FOUND, "ไม่พบ PO ที่ต้องการอนุมัติ", None
            so_number, current = po["so_number"], po["approval_status"]
            allowed = ["Pending Mgr 1"] + (["Pending Director"] if user_role == "Director" else [])
            if current not in allowed:
                conn.rollback()
                return NOT_ALLOWED, f"PO นี้ไม่อยู่ในสถานะที่รออนุมัติจากคุณ (สถานะปัจจุบัน: {current})", so_number
            if user_role == "Director":
                cur.execute("""UPDATE purchase_orders SET status = 'Approved', approval_status = 'Approved', last_modified_by = %s,
                                      approver_director_key = %s, approval_date_director = %s WHERE id = %s""",
                            (user_key, user_key, datetime.now(), po_id))
            else:
                cur.execute("""UPDATE purchase_orders SET status = 'Approved', approval_status = 'Approved', last_modified_by = %s,
                                      approver_manager1_key = %s, approval_date_manager1 = %s WHERE id = %s""",
                            (user_key, user_key, datetime.now(), po_id))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        app.release_connection(conn)
    if so_number:
        forward_if_all_approved(app, so_number)
    return OK, "อนุมัติรายการเรียบร้อยแล้ว", so_number


def reject_po(app, po_id, user_key, reason):
    """ตีกลับ PO ให้ผู้เปิด PO แก้ไข → (ผล, ข้อความ, เลข SO)"""
    reason = (reason or "").strip()
    if not reason:
        return NOT_ALLOWED, "กรุณาระบุเหตุผลที่ตีกลับ", None
    conn = app.get_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cur:
            cur.execute("SELECT user_key, po_number, so_number, status FROM purchase_orders WHERE id = %s FOR UPDATE", (po_id,))
            po = cur.fetchone()
            if not po:
                conn.rollback()
                return NOT_FOUND, "ไม่พบ PO ที่ต้องการปฏิเสธ", None
            if po["status"] != "Pending Approval":
                conn.rollback()
                return NOT_ALLOWED, f"PO นี้ไม่ได้อยู่ในสถานะรออนุมัติแล้ว (สถานะปัจจุบัน: {po['status']})", po["so_number"]
            cur.execute("""UPDATE purchase_orders SET status = 'Rejected', approval_status = 'Rejected',
                                  rejection_reason = %s, last_modified_by = %s WHERE id = %s""", (reason, user_key, po_id))
            cur.execute("INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id) VALUES (%s, %s, FALSE, %s)",
                        (po["user_key"], f"PO: {po['po_number']} ของคุณถูกปฏิเสธโดย Manager\nเหตุผล: {reason}", po_id))
            cur.execute("INSERT INTO audit_log (action, table_name, record_id, user_info, changes, timestamp) VALUES (%s, %s, %s, %s, %s, %s)",
                        ("PO Rejected", "purchase_orders", po_id, po["user_key"],
                         json.dumps({"rejected_by": user_key, "reason": reason}), datetime.now()))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        app.release_connection(conn)
    return OK, "ปฏิเสธ PO และส่งกลับให้ฝ่ายจัดซื้อเรียบร้อยแล้ว", po["so_number"]


def forward_if_all_approved(app, so_number):
    """PO ทุกใบของ SO อนุมัติครบ → SO เป็น 'PO Sent' แล้วแจ้ง HR ; คืนค่า True ถ้าส่งต่อให้ HR จริง"""
    conn = app.get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(id) FROM purchase_orders WHERE so_number = %s AND status NOT IN ('Draft', 'Rejected')", (so_number,))
            total = cur.fetchone()[0]
            cur.execute("SELECT COUNT(id) FROM purchase_orders WHERE so_number = %s AND status = 'Approved'", (so_number,))
            approved = cur.fetchone()[0]
            if not (total > 0 and total == approved):
                conn.rollback()
                return False
            cur.execute("""
                UPDATE commissions SET status = 'PO Sent'
                WHERE so_number = %s AND is_active = 1
                  AND status NOT IN ('Edit Requested', 'Edit Approved', 'Edit Review', 'HR Verified', 'Paid')
                  AND status NOT IN %s""", (so_number, SALES_SIDE_STATUSES))
            forwarded = cur.rowcount > 0
            if forwarded:
                cur.execute("SELECT sale_key FROM sales_users WHERE role = 'HR' AND status = 'Active'")
                for (hr_key,) in cur.fetchall():
                    cur.execute("INSERT INTO notifications (user_key_to_notify, message, is_read) VALUES (%s, %s, FALSE)",
                                (hr_key, f"SO: {so_number} มี PO ที่อนุมัติครบแล้ว รอการตรวจสอบจากท่าน"))
        conn.commit()
        return forwarded
    except Exception:
        conn.rollback()
        import traceback
        traceback.print_exc()
        return False
    finally:
        app.release_connection(conn)
