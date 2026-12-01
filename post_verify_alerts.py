"""SO/PO ที่ถูกแก้หลัง HR ตรวจ (HR Verified) หรือจ่ายแล้ว (Paid)

1) sync_so_status_after_po_save — กฎเปลี่ยนสถานะ SO ตอนจัดซื้อบันทึก PO (แทนการสั่ง UPDATE ตรงๆ เดิมที่ดึงสถานะถอยหลังมั่ว)
     • Paid            → ไม่แตะสถานะ (บันทึกเหตุการณ์ + แจ้ง ถ้าเป็น PO จริง ไม่ใช่ร่าง)
     • HR Verified     → PO จริง: กลับไป 'PO Sent' ให้ HR ตรวจใหม่ + บันทึกเหตุการณ์ + แจ้ง / ร่าง: ไม่แตะ
     • สถานะอื่นในคิว  → PO จริง: 'PO Sent' / ร่าง: 'PO In Progress' (ยกเว้น PO Sent อยู่แล้ว ไม่ถอยหลัง)
     • สถานะที่ถูกพัก (ขอแก้ไข SO) / ยกเลิก → ไม่แตะ
2) record_event — บันทึกลง so_post_verify_events และส่ง notification ให้ Director + HR ทุกคนที่ Active
   (ผู้จ่ายเงิน/กรรมการต้องรู้ว่า ใคร แก้อะไร ยังไง และ SO ไหนกลับไปรอตรวจแล้วอาจตกหล่น)
"""

PROTECTED_STATUSES = ('Cancelled', 'Cancelled by PU', 'Pending Transport Cancel',
                      'Edit Requested', 'Edit Approved', 'Edit Review')

# SO อยู่ฝั่งเซลส์/ผจก.ขาย (ถูกตีกลับ กำลังแก้ หรือรออนุมัติ) — การบันทึก/อนุมัติ PO ห้ามเปลี่ยนสถานะ
# ไม่งั้นใบที่ถูกตีกลับจะหายจากงานเซลส์ หรือข้ามการอนุมัติของ ผจก.ขาย (เคส SO6912ID017)
SALES_SIDE_STATUSES = ('Draft', 'Original', 'Edited', 'Pending Sale Manager Approval', 'Rejected by SM')

SALES_SIDE_TEXT = {'Rejected by SM': 'ถูก ผจก.ขาย ตีกลับ', 'Pending Sale Manager Approval': 'รอ ผจก.ขาย อนุมัติ'}


def sales_side_warning(so_number, so_status):
    """ข้อความเตือนจัดซื้อเมื่อ SO ไม่ได้อยู่ฝั่งจัดซื้อแล้ว ; สถานะอื่น = ว่าง"""
    if so_status not in SALES_SIDE_STATUSES:
        return ""
    return (f"⚠ SO {so_number} {SALES_SIDE_TEXT.get(so_status, 'อยู่ระหว่างเซลส์แก้ไข')}\n\n"
            "บันทึก PO แล้ว แต่สถานะ SO ไม่เปลี่ยน\nกรุณาพักการส่ง PO ให้ซัพ แล้วตรวจสอบกับเซลส์ก่อน")

EVENT_LABELS = {
    'PO_AFTER_VERIFY':        'มีการบันทึก/แก้ไข PO หลัง HR ตรวจแล้ว → SO กลับไปรอ HR ตรวจใหม่',
    'PO_ADDED_AFTER_PAID':    'มีการบันทึก/แก้ไข PO หลังจ่ายค่าคอมแล้ว (ไม่เปลี่ยนสถานะ ควรตรวจต้นทุนที่เปลี่ยน)',
    'PO_EDITED_AFTER_VERIFY': 'PO ถูกแก้ไขหลัง HR ตรวจแล้ว → SO กลับไปรอ HR ตรวจใหม่',
    'PO_EDITED_AFTER_PAID':   'PO ถูกแก้ไขหลังจ่ายค่าคอมแล้ว (ไม่เปลี่ยนสถานะ ควรตรวจต้นทุนที่เปลี่ยน)',
    'SO_EDITED_AFTER_VERIFY': 'SO ถูกแก้ไขหลัง HR ตรวจแล้ว → SO กลับไปรอ HR ตรวจใหม่',
    'PO_EDITED_BY_DIRECTOR':  'กรรมการแก้ไข PO หลัง HR ตรวจ/จ่ายแล้ว (ไม่เปลี่ยนสถานะ)',
}

# กรรมการแก้ PO: ไม่ย้อนสถานะ ไม่แจ้งเตือน เก็บเป็นประวัติที่ถือว่ารับทราบแล้ว
DIRECTOR_EVENT = 'PO_EDITED_BY_DIRECTOR'

# สถานะที่ถือว่า "ยังรอ HR ตรวจ/จ่าย" — ใช้แยกเหตุการณ์ที่ตกค้างอยู่
FINAL_STATUSES = ('HR Verified', 'Paid')

# SO ที่ไม่ต้องแจ้ง/ไม่ต้องแสดงในหน้าตกค้าง: งาน CT เป็นของบริษัท ไม่คิดค่าคอม และ sale ที่ Inactive แล้ว
NON_COMMISSION_SALE_KEYS = ('Sale Center', 'CHARITA-CT')


def is_eligible_sale(cursor, sale_key):
    if not sale_key or sale_key in NON_COMMISSION_SALE_KEYS:
        return False
    cursor.execute("SELECT status FROM sales_users WHERE sale_key = %s", (sale_key,))
    row = cursor.fetchone()
    return bool(row and row[0] == 'Active')


def record_event(cursor, so_number, event_type, by_user, old_status, new_status, po_number=None, detail=''):
    """บันทึกเหตุการณ์ + แจ้งเตือน Director/HR (ทำภายใน transaction ของผู้เรียก ผู้เรียก commit เอง)
    ครอบด้วย savepoint: ถ้าส่วนแจ้งเตือนพัง จะย้อนเฉพาะส่วนนี้ ไม่ทำให้การบันทึก PO/SO ของผู้เรียกพังตาม"""
    cursor.execute("SAVEPOINT pv_alert")
    try:
        _record_event_inner(cursor, so_number, event_type, by_user, old_status, new_status, po_number, detail)
        cursor.execute("RELEASE SAVEPOINT pv_alert")
    except Exception as e:
        cursor.execute("ROLLBACK TO SAVEPOINT pv_alert")
        print(f"[post_verify_alerts] record_event error (SO {so_number}): {e}")


def _record_event_inner(cursor, so_number, event_type, by_user, old_status, new_status, po_number=None, detail=''):
    """บันทึกเหตุการณ์ + แจ้งเตือน Director/HR (ทำภายใน transaction ของผู้เรียก ผู้เรียก commit เอง)"""
    cursor.execute("""
        SELECT sale_key, customer_name, commission_month, commission_year
        FROM commissions WHERE so_number = %s AND is_active = 1 LIMIT 1
    """, (so_number,))
    row = cursor.fetchone()
    sale_key, customer, cm, cy = (row if row else (None, None, None, None))
    if not is_eligible_sale(cursor, sale_key):
        return          # งาน CT (ของบริษัท ไม่คิดค่าคอม) หรือ sale ที่ Inactive → ไม่บันทึก ไม่แจ้งเตือน
    cursor.execute("""
        INSERT INTO so_post_verify_events
            (so_number, event_type, po_number, old_status, new_status, detail, changed_by, sale_key, customer_name)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
    """, (so_number, event_type, po_number, old_status, new_status, detail, by_user, sale_key, customer))

    if event_type == DIRECTOR_EVENT:
        cursor.execute("UPDATE so_post_verify_events SET ack_by = %s, ack_at = NOW() "
                       "WHERE so_number = %s AND event_type = %s AND ack_at IS NULL",
                       (by_user, so_number, event_type))
        return

    label = EVENT_LABELS.get(event_type, event_type)
    msg = (f"⚠ แจ้งเตือน: SO {so_number}\n{label}\n"
           f"โดย: {by_user or '-'}"
           + (f"\nPO: {po_number}" if po_number else "")
           + f"\nสถานะ SO: {old_status} → {new_status}"
           + (f"\n{detail}" if detail else "")
           + (f"\nรอบค่าคอม: {cm}/{cy}" if cm else "")
           + "\n(ดูที่หน้า HR แท็บ \"6. แจ้งเตือน/SO ตกค้าง\")")
    cursor.execute("SELECT sale_key FROM sales_users WHERE role IN ('Director', 'HR') AND status = 'Active'")
    for (uk,) in cursor.fetchall():
        cursor.execute("""
            INSERT INTO notifications (user_key_to_notify, message, is_read)
            VALUES (%s, %s, FALSE)
        """, (uk, msg))


def is_director(cursor, user_key):
    """ดูตำแหน่งจริงจาก sales_users (สิทธิ์ระดับกรรมการเฉพาะหน้าจอ HR ไม่นับ)"""
    if not user_key:
        return False
    cursor.execute("SELECT role FROM sales_users WHERE sale_key = %s", (user_key,))
    row = cursor.fetchone()
    return bool(row and row[0] == 'Director')


def sync_so_status_after_po_save(cursor, so_number, po_number, is_draft, by_user, detail=''):
    """กฎใหม่ (ทางเลือก ข.) แทน UPDATE commissions SET status='PO Sent'/'PO In Progress' แบบไม่ดูสถานะเดิม
    คืนค่าสถานะ SO หลังจัดการ (หรือ None ถ้าไม่พบ SO)"""
    if not so_number:
        return None
    cursor.execute("SELECT id, status FROM commissions WHERE so_number = %s AND is_active = 1 FOR UPDATE", (so_number,))
    row = cursor.fetchone()
    if not row:
        return None
    cid, st = row

    if st in PROTECTED_STATUSES or st in SALES_SIDE_STATUSES:
        return st

    if st in FINAL_STATUSES and is_director(cursor, by_user):
        if not is_draft:
            record_event(cursor, so_number, DIRECTOR_EVENT, by_user, st, st, po_number, detail)
        return st

    if st == 'Paid':
        if not is_draft:
            record_event(cursor, so_number, 'PO_ADDED_AFTER_PAID', by_user, 'Paid', 'Paid', po_number, detail)
        return st

    if st == 'HR Verified':
        if is_draft:
            return st
        cursor.execute("UPDATE commissions SET status = 'PO Sent' WHERE id = %s", (cid,))
        record_event(cursor, so_number, 'PO_AFTER_VERIFY', by_user, 'HR Verified', 'PO Sent', po_number, detail)
        return 'PO Sent'

    if is_draft:
        if st == 'PO Sent':
            return st                      # ไม่ถอยหลังจากที่ส่งให้ HR แล้ว
        if st != 'PO In Progress':
            cursor.execute("UPDATE commissions SET status = 'PO In Progress' WHERE id = %s", (cid,))
        return 'PO In Progress'
    if st != 'PO Sent':
        cursor.execute("UPDATE commissions SET status = 'PO Sent' WHERE id = %s", (cid,))
    return 'PO Sent'


def record_po_edit_if_post_verify(cursor, so_number, po_number, by_user, detail=''):
    """เรียกเมื่อ PO ที่มีอยู่แล้วถูกแก้ไข: ถ้า SO อยู่ HR Verified → กลับ PO Sent ให้ HR ตรวจใหม่ + แจ้ง
    ถ้า Paid → แจ้งอย่างเดียว ไม่เปลี่ยนสถานะ สถานะอื่นไม่ทำอะไร คืนสถานะ SO หลังจัดการ"""
    if not so_number:
        return None
    cursor.execute("SELECT id, status FROM commissions WHERE so_number = %s AND is_active = 1 FOR UPDATE", (so_number,))
    row = cursor.fetchone()
    if not row:
        return None
    cid, st = row
    if st in FINAL_STATUSES and is_director(cursor, by_user):
        record_event(cursor, so_number, DIRECTOR_EVENT, by_user, st, st, po_number, detail)
        return st
    if st == 'HR Verified':
        cursor.execute("UPDATE commissions SET status = 'PO Sent' WHERE id = %s", (cid,))
        record_event(cursor, so_number, 'PO_EDITED_AFTER_VERIFY', by_user, 'HR Verified', 'PO Sent', po_number, detail)
        return 'PO Sent'
    if st == 'Paid':
        record_event(cursor, so_number, 'PO_EDITED_AFTER_PAID', by_user, 'Paid', 'Paid', po_number, detail)
    return st


def record_po_edit_by_id(cursor, po_id, by_user, detail=''):
    """เหมือน record_po_edit_if_post_verify แต่รับรหัส PO (ค้นเลข SO / เลข PO ให้เอง) — ไว้เสียบในหน้าต่างแก้ PO"""
    cursor.execute("SELECT so_number, po_number FROM purchase_orders WHERE id = %s", (po_id,))
    row = cursor.fetchone()
    if not row:
        return None
    return record_po_edit_if_post_verify(cursor, row[0], row[1], by_user, detail)


def sync_lots_after_hr_verify(cursor, commission_ids):
    """SO ที่เป็น Lot โครงการ: HR ตรวจผ่าน = ถือว่า "วางบิลแล้ว" และคิดธงเก็บเงินครบ/ครบเงื่อนไขใหม่
    ต้องเรียกจาก **ทุกทาง** ที่เปลี่ยน SO เป็น HR Verified ไม่งั้น Lot จะถูกตัดออกจากการคิดค่าคอมเงียบๆ
    (เคส SO6909ID014-L4) · กติกาเก็บเงินครบตรงกับ project_screen._sync_payment_collected (ส่วนต่าง >= 0)
    ครอบด้วย savepoint: ถ้าพัง การตรวจอนุมัติของ HR ยังสำเร็จ
    คืนข้อความเตือนของ Lot ที่ยังไม่ครบเงื่อนไข (list) ; อัปเดตไม่สำเร็จก็เตือน"""
    ids = [int(i) for i in commission_ids]
    if not ids:
        return []
    cursor.execute("SAVEPOINT lot_sync")
    try:
        cursor.execute("""
            UPDATE project_lots l
            SET invoice_recorded_flag = TRUE,
                payment_collected_flag = (COALESCE(c.difference_amount, -1) >= 0),
                payment_collected_date = CASE WHEN COALESCE(c.difference_amount, -1) >= 0
                                              THEN COALESCE(l.payment_collected_date, CURRENT_DATE) END,
                kpi_qualified_flag = (COALESCE(l.delivered_flag, FALSE) AND COALESCE(c.difference_amount, -1) >= 0),
                status = CASE WHEN l.delivered_flag AND COALESCE(c.difference_amount, -1) >= 0 THEN 'Collected'
                              ELSE 'Invoiced' END
            FROM commissions c
            WHERE c.so_number = l.so_number AND c.is_active = 1 AND c.id = ANY(%s)
              AND l.status IS DISTINCT FROM 'Cancelled'
            RETURNING l.so_number, COALESCE(l.delivered_flag, FALSE), l.payment_collected_flag
        """, (ids,))
        rows = cursor.fetchall()
        cursor.execute("RELEASE SAVEPOINT lot_sync")
    except Exception as e:
        cursor.execute("ROLLBACK TO SAVEPOINT lot_sync")
        print(f"[post_verify_alerts] sync_lots_after_hr_verify error: {e}")
        return ["อัปเดตข้อมูล Lot โครงการไม่สำเร็จ — ตรวจธง Lot ที่หน้าจัดการโครงการก่อนคิดค่าคอม"]
    warnings = []
    for so_number, delivered, paid in rows:
        missing = [text for ok, text in ((delivered, "ยังไม่บันทึกว่าส่งของแล้ว"), (paid, "ยังเก็บเงินไม่ครบ")) if not ok]
        if missing:
            warnings.append(f"{so_number}: {' และ '.join(missing)}")
    return warnings


def lot_warning_text(warnings):
    """ข้อความต่อท้ายกล่องแจ้งผลการตรวจ ; ไม่มี Lot ติดเงื่อนไข = ว่าง"""
    if not warnings:
        return ""
    shown = "\n".join(warnings[:10]) + (f"\n... และอีก {len(warnings) - 10} รายการ" if len(warnings) > 10 else "")
    return f"\n\n⚠ Lot โครงการต่อไปนี้จะยังไม่ถูกคิดค่าคอม:\n{shown}"


# ── กด "บันทึก" โดยไม่ได้เปลี่ยนค่า ไม่ถือว่าแก้ PO ─────────────────────────────
# ฟิลด์ที่ระบบเปลี่ยนเอง ไม่ใช่การแก้ของผู้ใช้
_VOLATILE_COLUMNS = {"id", "purchase_order_id", "timestamp", "updated_at", "last_modified_by"}


def _normal(value):
    """ว่าง / None / 0 / False ถือว่าเท่ากัน (หน้าต่างบันทึกเขียนค่าว่างเป็น '' หรือ 0) ; ตัวเลขปัด 2 ตำแหน่ง"""
    if value is None or value is False:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, bool):
        return "Y"
    try:
        number = round(float(value), 2)
    except (TypeError, ValueError):
        return str(value)
    return "" if number == 0 else number


def _rows(cursor, sql, po_id):
    cursor.execute(sql, (po_id,))
    names = [d[0] for d in cursor.description]
    return [{n: _normal(v) for n, v in zip(names, row) if n not in _VOLATILE_COLUMNS} for row in cursor.fetchall()]


def po_snapshot(cursor, po_id):
    """ค่าของ PO ทั้งใบ (หัว, รายการสินค้า, การจ่ายเงิน) ใช้เทียบก่อน/หลังบันทึก ; อ่านไม่ได้คืน None"""
    cursor.execute("SAVEPOINT po_snap")
    try:
        header = _rows(cursor, "SELECT * FROM purchase_orders WHERE id = %s", po_id)
        items = _rows(cursor, "SELECT * FROM purchase_order_items WHERE purchase_order_id = %s", po_id)
        payments = _rows(cursor, "SELECT * FROM purchase_order_payments WHERE purchase_order_id = %s", po_id)
        cursor.execute("RELEASE SAVEPOINT po_snap")
    except Exception as e:
        cursor.execute("ROLLBACK TO SAVEPOINT po_snap")
        print(f"[post_verify_alerts] po_snapshot error: {e}")
        return None
    order = lambda rows: sorted(rows, key=lambda r: repr(sorted(r.items())))
    return {"header": header[0] if header else {}, "items": order(items), "payments": order(payments)}


def po_changed_fields(before, after):
    """ชื่อส่วนที่เปลี่ยน ; ว่าง = ไม่มีอะไรเปลี่ยน"""
    old, new = before["header"], after["header"]
    changed = [k for k in sorted(set(old) | set(new)) if old.get(k, "") != new.get(k, "")]
    if before["items"] != after["items"]:
        changed.append("รายการสินค้า")
    if before["payments"] != after["payments"]:
        changed.append("การจ่ายเงิน")
    return changed


def record_po_edit_if_changed(cursor, po_id, before, by_user, detail=''):
    """เรียกหลังเขียนข้อมูล PO ครบแล้ว (ก่อน commit): บันทึกเหตุการณ์/ดึง SO กลับ เฉพาะเมื่อมีค่าเปลี่ยนจริง
    เทียบไม่ได้ (before เป็น None) ถือว่าเปลี่ยน กันการแก้หลุดโดยไม่มีใครรู้"""
    after = po_snapshot(cursor, po_id) if before is not None else None
    if before is not None and after is not None:
        changed = po_changed_fields(before, after)
        if not changed:
            return None
        shown = ", ".join(changed[:6]) + (f" และอีก {len(changed) - 6}" if len(changed) > 6 else "")
        detail = f"{detail} · ที่เปลี่ยน: {shown}" if detail else f"ที่เปลี่ยน: {shown}"
    return record_po_edit_by_id(cursor, po_id, by_user, detail)

