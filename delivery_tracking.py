"""แท็บ "ติดตามส่งของ" — ข้อมูลชุดเดียว 2 มุมมอง

มุมเซลส์   : ตาม SO (วันส่งลูกค้า เทียบกับวันรับของช้าที่สุด) + ปุ่มเลื่อนวันส่ง
มุมจัดซื้อ : ตามซัพ (เฉพาะรายการสั่งผลิต MT) ดับเบิลคลิกเพื่ออัปเดต B/C

จัดซื้อเลื่อนได้แค่ B/C ; เซลส์เป็นคนเลื่อนวันส่งลูกค้า
requested_date = วันแรกที่ตกลงกับลูกค้า (ไม่เขียนทับ) ; delivery_date / date_to_customer = วันส่งล่าสุด
"""
import re
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import messagebox

import pandas as pd
import psycopg2.extras
from customtkinter import CTkToplevel, CTkFrame, CTkLabel, CTkButton, CTkEntry, CTkFont, CTkCheckBox

import po_delivery
from canvas_board import BoardCanvas, clean_text
from custom_widgets import DateSelector

SALE, SALES_MANAGER = "Sale", "Sales Manager"
CLOSED_STATUSES = ("Paid", "Cancelled", "HR Verified")
OLD_DAYS = 14                  # ยังไม่มีวันส่งจริง (E) จึงซ่อน SO ที่เลยวันส่งมานานแล้ว
LEVEL_ORDER = {"late": 0, "tight": 1, "unknown": 2, None: 3, "ok": 4}


# ----------------------------------------------------------------------------- ฟังก์ชันล้วน (มีเทสต์)
def _day(value):
    return None if value is None or pd.isna(value) or value == "" else pd.Timestamp(value).date()


def _text(value):
    return value.strip() if isinstance(value, str) else ""


def current_terms(row):
    """(วันส่งล่าสุด, เวลา, จำนวนวันที่เลื่อนได้) — เลื่อนวันแล้วถือเป็นวันยืนยัน ไม่มีช่วงยืดหยุ่น"""
    wanted = _day(row.get("requested_date"))
    current = _day(row.get("date_to_customer")) or _day(row.get("delivery_date")) or wanted
    flex = row.get("requested_flex_days")
    flex = 0 if flex is None or pd.isna(flex) or current != wanted else int(flex)
    return current, _text(row.get("requested_time")), flex


def so_result(row, items):
    """(ระดับ, ข้อความ, (C ช้าที่สุด หรือ None)) ของ SO 1 ใบ ; ไม่มีรายการ MT = (None, "-", None)"""
    if not items:
        return None, "-", None
    latest, missing = po_delivery.latest_pickup(items)
    current, time, flex = current_terms(row)
    result = po_delivery.lateness(current, time, flex, latest, missing)
    if not result:
        return None, "ยังไม่ระบุวันส่ง", latest
    return result[0], _short(result[0], current, latest, missing), latest


def _short(level, current, latest, missing):
    days = (date.fromisoformat(latest[0]) - current).days if latest else None
    if level == "late":
        return f"ของมาช้า {days} วัน" if days else "ของมาหลังเวลานัด"
    if level == "unknown":
        return f"ยังไม่ลงวันรับของ {missing} รายการ" if missing else "ยังไม่ลงวันรับของ"
    if level == "tight":
        return f"ช้า {days} วัน (ยังเลื่อนได้)" if days > 0 else "กระชั้น (วันเดียวกัน)"
    return "ทัน"


def check_reschedule(old_day, old_time, new_day, new_time, reason, bill_date=None, today=None):
    """ข้อความผิดพลาดของการเลื่อนวันส่ง (ผ่าน = None) ; วันที่เป็น date"""
    if new_day is None:
        return "กรุณาเลือกวันส่งใหม่ให้ครบ (วัน เดือน ปี)"
    if new_time and not re.fullmatch(r"([01]\d|2[0-3]):[0-5]\d", new_time):
        return f"เวลา '{new_time}' ไม่ถูกต้อง (ตัวอย่าง 07:00, 13:30)"
    if (new_day, new_time or "") == (old_day, old_time or ""):
        return "วันและเวลาเหมือนเดิม ไม่ได้เลื่อน"
    if new_day != old_day and new_day < (today or date.today()):
        return "วันส่งใหม่ต้องไม่ย้อนหลัง"
    bill = _day(bill_date)
    if bill and new_day < bill:
        return "วันส่งใหม่ต้องไม่ก่อนวันที่เปิด SO"
    if not (reason or "").strip():
        return "กรุณาใส่เหตุผลที่เลื่อน"
    return None


def can_confirm(role, user_key, sale_key, status):
    """ยืนยันส่งแล้ว: Sales Manager หรือเซลส์เจ้าของ SO (SO ที่ปิดค่าคอมแล้วก็ยืนยันได้)"""
    if status == "Cancelled":
        return False
    return role == SALES_MANAGER or (role == SALE and sale_key == user_key)


def can_reschedule(role, user_key, sale_key, status):
    """เลื่อนวันส่งได้: Sales Manager หรือเซลส์เจ้าของ SO และ SO ยังไม่ปิดงาน"""
    return status not in CLOSED_STATUSES and can_confirm(role, user_key, sale_key, status)


def delivery_outcome(delivered, due):
    """ส่งจริงเทียบกับวันนัดล่าสุด → (ระดับ "ok" / "late" / None, ข้อความ)"""
    if due is None:
        return None, "ส่งแล้ว"
    days = (delivered - due).days
    if days > 0:
        return "late", f"ส่งช้า {days} วัน"
    return "ok", "ส่งตรงนัด" if days == 0 else f"ส่งก่อนนัด {-days} วัน"


PU_FIELDS = ("pickup_date", "pickup_time", "ready_date", "ready_time")      # เรียงตามความสำคัญที่จะแสดง
PU_FIELD_TH = {"pickup_date": "รับของ", "pickup_time": "เวลารับของ", "ready_date": "ผลิตเสร็จ",
               "ready_time": "เวลาผลิตเสร็จ"}


def purchasing_moves(logs):
    """ประวัติจัดซื้อ (แถวละ 1 ช่อง) → [ครั้งที่เลื่อน] เรียงเก่าไปใหม่ ; บันทึกครั้งเดียวกันของรายการเดียวกันรวมเป็นครั้งเดียว
    การลงวันครั้งแรก (ค่าเดิมว่าง) ไม่นับว่าเลื่อน"""
    events = {}
    for row in logs:
        if row["field"] not in PU_FIELDS or not row["old_value"]:
            continue
        event = events.setdefault((row["changed_at"], row["po_id"], row["item_key"]), dict(row, changes={}))
        event["changes"][row["field"]] = (row["old_value"], row["new_value"])
    out = []
    for key in sorted(events):
        event = events[key]
        texts = []
        for field in PU_FIELDS:
            if field in event["changes"]:
                old, new = event["changes"][field]
                if field.endswith("_date"):
                    old, new = po_delivery.th_date(old), po_delivery.th_date(new)
                texts.append(f"{PU_FIELD_TH[field]} {old} → {new or '-'}")
        event["text"] = ", ".join(texts)
        out.append(event)
    return out


def moves_for(cur, so_numbers):
    """{เลข SO: [ครั้งที่จัดซื้อเลื่อน]} — cur ต้องคืนแถวแบบ dict"""
    cur.execute("""
        SELECT p.so_number, p.po_number, l.po_id, l.item_key, l.field, l.old_value, l.new_value, l.reason,
               l.changed_by, l.changed_at
        FROM po_item_delivery_log l JOIN purchase_orders p ON p.id = l.po_id
        WHERE p.so_number = ANY(%s) AND p.status NOT IN ('Cancelled', 'Cancelled by PU', 'Rejected', 'Rejected by SM')
        ORDER BY l.id
    """, (list(so_numbers),))
    by_so = {}
    for row in cur.fetchall():
        by_so.setdefault(row["so_number"], []).append(dict(row))
    return {so: purchasing_moves(rows) for so, rows in by_so.items()}


# ----------------------------------------------------------------------------- โหลดข้อมูล
def _read(app_container, work):
    conn = app_container.get_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            return work(cur)
    finally:
        conn.rollback()
        app_container.release_connection(conn)


_SQL_SO = """
    SELECT DISTINCT ON (c.so_number) c.so_number, c.customer_name, c.sale_key, c.status, c.delivery_date,
           c.date_to_customer, c.requested_date, c.requested_time, c.requested_flex_days
    FROM commissions c WHERE c.is_active = 1 AND {where} ORDER BY c.so_number, c.id DESC
"""


def delivered_for(cur, so_numbers):
    """{เลข SO: แถวยืนยันส่งแล้ว} (ไม่นับที่ถูกยกเลิก) — cur ต้องคืนแถวแบบ dict"""
    cur.execute("SELECT * FROM so_delivered WHERE cancelled_at IS NULL AND so_number = ANY(%s)", (list(so_numbers),))
    return {r["so_number"]: dict(r) for r in cur.fetchall()}


def delivered_info(app_container, so_number):
    return _read(app_container, lambda cur: delivered_for(cur, [so_number]).get(so_number))


def load_sales(app_container, sale_key=None, show_old=False, today=None):
    """[dict] ต่อ SO ที่ยังไม่ปิดงาน ; sale_key = เห็นเฉพาะของเซลส์คนนั้น"""
    cutoff = (today or date.today()) - timedelta(days=OLD_DAYS)

    def work(cur):
        where, params = "c.status <> ALL(%s)", [list(CLOSED_STATUSES)]
        if sale_key:
            where += " AND c.sale_key = %s"
            params.append(sale_key)
        cur.execute(_SQL_SO.format(where=where), params)
        rows = [dict(r) for r in cur.fetchall()]
        sos = [r["so_number"] for r in rows]
        items = po_delivery.items_for(cur, sos)
        cur.execute("SELECT so_number, count(*) AS n, (array_agg(old_date ORDER BY id))[1] AS first_date "
                    "FROM so_delivery_log WHERE so_number = ANY(%s) GROUP BY so_number", (sos,))
        history = {r["so_number"]: r for r in cur.fetchall()}
        return rows, items, history, delivered_for(cur, sos), moves_for(cur, sos)

    rows, items, history, done, moves = _read(app_container, work)
    by_so = {}
    for item in items:
        by_so.setdefault(item["so_number"], []).append(item)
    out = []
    for r in rows:
        current, time, flex = current_terms(r)
        sent = done.get(r["so_number"])
        shown_date = sent["delivered_date"] if sent else current
        if not show_old and shown_date and shown_date < cutoff:
            continue
        r["delivered"] = sent["delivered_date"] if sent else None
        level, text, latest = so_result(r, by_so.get(r["so_number"]))
        log = history.get(r["so_number"])
        r["pu_moves"] = moves.get(r["so_number"], [])
        r.update(current=current, time=time, flex=flex, level=level, result=text, latest=latest,
                 mt=len(by_so.get(r["so_number"], [])), moved=int(log["n"]) if log else 0,
                 first=(_day(r.get("requested_date")) or (_day(log["first_date"]) if log else None)))
        out.append(r)
    out.sort(key=lambda r: (LEVEL_ORDER[r["level"]], r["current"] or date.max, r["so_number"]))
    return out


def load_purchasing(app_container):
    """[dict] รายการ MT ของ SO ที่ยังไม่ปิดงาน พร้อมวันส่งลูกค้าล่าสุดและผลทัน/ไม่ทัน"""
    def work(cur):
        items = po_delivery.items_for(cur)
        sos = list({i["so_number"] for i in items})
        cur.execute(_SQL_SO.format(where="c.so_number = ANY(%s)"), (sos,))
        return items, {r["so_number"]: dict(r) for r in cur.fetchall()}, delivered_for(cur, sos)

    items, sales, done = _read(app_container, work)
    out = []
    for item in items:
        so = sales.get(item["so_number"])
        if so is None or so["status"] == "Cancelled" or item["so_number"] in done:     # ส่งลูกค้าแล้ว ไม่ต้องตาม
            continue
        current, time, flex = current_terms(so)
        values = po_delivery.clean(item)
        pickup = (values["pickup_date"], values["pickup_time"] or "") if values["pickup_date"] else None
        result = po_delivery.lateness(current, time, flex, pickup)
        level = result[0] if result else None
        item.update(values=values, current=current, time=time, level=level,
                    result=_short(level, current, pickup, 0) if level else "-",
                    sale_key=so["sale_key"], customer_name=so["customer_name"])
        out.append(item)
    return out


def so_summary(app_container, so_number):
    """ข้อมูลฝั่งลูกค้าของ SO 1 ใบ: ลูกค้า เซลส์ วันนัดส่งล่าสุด และวันส่งจริง (ถ้ามี)"""
    def work(cur):
        cur.execute(_SQL_SO.format(where="c.so_number = %s"), (so_number,))
        return dict(cur.fetchone() or {}), delivered_for(cur, [so_number]).get(so_number)

    row, sent = _read(app_container, work)
    due, time, flex = current_terms(row)
    return {"customer": clean_text(row.get("customer_name")), "sale_key": row.get("sale_key"), "due": due,
            "time": time, "flex": flex, "delivered": sent["delivered_date"] if sent else None}


def history_lines(app_container, so_number):
    """ประวัติการเลื่อนทั้งสองฝั่ง เรียงเก่าไปใหม่ เป็นข้อความพร้อมแสดง"""
    def work(cur):
        cur.execute("SELECT * FROM so_delivery_log WHERE so_number = %s ORDER BY id", (so_number,))
        return [dict(r) for r in cur.fetchall()], moves_for(cur, [so_number]).get(so_number, [])

    sales, purchasing = _read(app_container, work)
    entries = [(h["changed_at"], h["changed_by"], "เลื่อนวันส่งลูกค้า "
                f"{po_delivery.th_date(h['old_date'], h['old_time'])} → {po_delivery.th_date(h['new_date'], h['new_time'])}",
                h["reason"]) for h in sales]
    entries += [(m["changed_at"], m["changed_by"], f"จัดซื้อ {m['po_number']} · {m['item_key']}: {m['text']}", m["reason"])
                for m in purchasing]
    return [f"{when:%d/%m %H:%M} โดย {who or '-'}\n   {what}\n   เหตุผล: {why or '-'}"
            for when, who, what, why in sorted(entries, key=lambda e: e[0])]


# ----------------------------------------------------------------------------- บันทึก
def log_change(cur, so_number, old_day, new_day, old_time, new_time, reason, user_key):
    """ประวัติ 1 ครั้ง + แจ้งจัดซื้อเจ้าของ PO ที่มีของสั่งผลิตใน SO นี้ — ผู้เรียกเป็นคน commit"""
    cur.execute("INSERT INTO so_delivery_log (so_number, old_date, new_date, old_time, new_time, reason, changed_by) "
                "VALUES (%s, %s, %s, %s, %s, %s, %s)",
                (so_number, old_day, new_day, old_time or None, new_time or None, reason, user_key))
    message = (f"เลื่อนวันส่ง {so_number}: {po_delivery.th_date(old_day, old_time or None)} → "
               f"{po_delivery.th_date(new_day, new_time or None)} ({reason[:80]})")
    cur.execute("""
        INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id)
        SELECT DISTINCT ON (p.user_key) p.user_key, %s, FALSE, p.id
        FROM purchase_orders p JOIN purchase_order_items i ON i.purchase_order_id = p.id
        WHERE p.so_number = %s AND UPPER(TRIM(i.status)) = 'MT' AND COALESCE(p.user_key, '') NOT IN ('', %s)
          AND p.status NOT IN ('Cancelled', 'Cancelled by PU', 'Rejected', 'Rejected by SM')
        ORDER BY p.user_key, p.id
    """, (message, so_number, user_key or ""))


def _check_owner(cur, so_number, user_key, role):
    cur.execute("SELECT sale_key, status FROM commissions WHERE so_number = %s AND is_active = 1 ORDER BY id DESC LIMIT 1",
                (so_number,))
    head = cur.fetchone()
    if not head:
        raise ValueError(f"ไม่พบ SO {so_number}")
    if not can_confirm(role, user_key, head["sale_key"], head["status"]):
        raise ValueError("ยืนยันการส่งได้เฉพาะเซลส์เจ้าของ SO หรือ Sales Manager")


def mark_delivered(cur, so_number, day, user_key, role, today=None):
    """ยืนยันว่าส่งลูกค้าแล้ว (ไม่แตะค่าคอมและสถานะ SO) — ผู้เรียกเป็นคน commit ; ผิดกติกา = ValueError"""
    if day is None:
        raise ValueError("กรุณาเลือกวันที่ส่งจริงให้ครบ (วัน เดือน ปี)")
    if day > (today or date.today()):
        raise ValueError("วันส่งจริงต้องไม่เป็นวันล่วงหน้า")
    _check_owner(cur, so_number, user_key, role)
    cur.execute("INSERT INTO so_delivered (so_number, delivered_date, confirmed_by) VALUES (%s, %s, %s) "
                "ON CONFLICT (so_number) WHERE cancelled_at IS NULL DO NOTHING RETURNING id", (so_number, day, user_key))
    if not cur.fetchone():
        raise ValueError("SO นี้ถูกยืนยันส่งแล้วไปก่อนหน้านี้")


def cancel_delivered(cur, so_number, user_key, role):
    """กดผิด → ยกเลิกการยืนยัน (เก็บแถวเดิมไว้เป็นประวัติ)"""
    _check_owner(cur, so_number, user_key, role)
    cur.execute("UPDATE so_delivered SET cancelled_by = %s, cancelled_at = NOW() "
                "WHERE so_number = %s AND cancelled_at IS NULL", (user_key, so_number))


def write(app_container, work, parent):
    """ทำ work(cur) แล้ว commit ; ผิดกติกา/ผิดพลาด = แจ้งผู้ใช้แล้วคืน False"""
    conn = app_container.get_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            work(cur)
        conn.commit()
        return True
    except ValueError as e:
        conn.rollback()
        messagebox.showwarning("บันทึกไม่ได้", str(e), parent=parent)
    except Exception as e:
        conn.rollback()
        messagebox.showerror("Error", f"บันทึกไม่สำเร็จ: {e}", parent=parent)
    finally:
        app_container.release_connection(conn)
    return False


def undo_delivered(app_container, so_number, parent):
    """ถามยืนยันแล้วยกเลิก "ส่งแล้ว" ; คืน True เมื่อยกเลิกจริง"""
    if not messagebox.askyesno("ยกเลิกส่งแล้ว", f"{so_number}: ยกเลิกการยืนยันว่าส่งแล้ว ใช่ไหม", parent=parent):
        return False
    return write(app_container, lambda cur: cancel_delivered(
        cur, so_number, app_container.current_user_key,
        getattr(app_container, "current_user_role", "") or ""), parent)


def reschedule(cur, so_number, new_day, new_time, reason, user_key, role, today=None):
    """เลื่อนวันส่งลูกค้า (ไม่แตะวันแรกที่ตกลง และไม่ย้ายรอบค่าคอม) — ผู้เรียกเป็นคน commit
    cur ต้องคืนแถวแบบ dict ; ผิดกติกา = ValueError"""
    sql = ("SELECT id, status, sale_key, bill_date, delivery_date, date_to_customer, requested_date, requested_time "
           "FROM commissions WHERE so_number = %s AND is_active = 1 ORDER BY id DESC FOR UPDATE")
    cur.execute(sql, (so_number,))
    rows = [dict(r) for r in cur.fetchall()]
    if not rows:
        raise ValueError(f"ไม่พบ SO {so_number}")
    head = rows[0]
    if not can_reschedule(role, user_key, head["sale_key"], None):
        raise ValueError("เลื่อนวันส่งได้เฉพาะเซลส์เจ้าของ SO หรือ Sales Manager")
    if head["status"] in CLOSED_STATUSES:
        raise ValueError("SO นี้ปิดงานแล้ว เลื่อนวันส่งไม่ได้")
    if delivered_for(cur, [so_number]):
        raise ValueError("SO นี้ยืนยันส่งแล้ว เลื่อนวันส่งไม่ได้")
    old_day, old_time, _flex = current_terms(head)
    new_time, reason = (new_time or "").strip(), (reason or "").strip()
    error = check_reschedule(old_day, old_time, new_day, new_time, reason, head["bill_date"], today)
    if error:
        raise ValueError(error)
    before = {r["id"]: r["status"] for r in rows}
    cur.execute("UPDATE commissions SET delivery_date = %s, date_to_customer = %s, requested_time = %s "
                "WHERE so_number = %s AND is_active = 1 RETURNING id, status",
                (new_day, new_day, new_time or None, so_number))
    # trigger ในฐานข้อมูลอาจเปลี่ยนสถานะเมื่อแถวถูก UPDATE (SO ที่ไม่มีผู้อนุมัติ) — ห้ามให้การเลื่อนวันทำสถานะเปลี่ยน
    if any(r["status"] != before.get(r["id"]) for r in cur.fetchall()):
        raise ValueError("เลื่อนไม่ได้: ระบบจะเปลี่ยนสถานะ SO ใบนี้กลับไปรอ Sales Manager อนุมัติ กรุณาแจ้งผู้ดูแลระบบ")
    log_change(cur, so_number, old_day, new_day, old_time, new_time, reason, user_key)


# ----------------------------------------------------------------------------- หน้าจอ
MAX_CARDS = 120
LEVEL_STYLE = {   # (แถบซ้าย, พื้นป้าย, ตัวอักษร)
    "late": ("#DC2626", "#FEE2E2", "#B91C1C"), "tight": ("#F59E0B", "#FEF3C7", "#92400E"),
    "ok": ("#16A34A", "#DCFCE7", "#166534"), "unknown": ("#9CA3AF", "#E5E7EB", "#4B5563"),
    None: ("#CBD5E1", "#F3F4F6", "#6B7280")}


def days_left(current, today=None):
    return None if current is None else (current - (today or date.today())).days


def days_text(n):
    if n is None:
        return "ยังไม่ระบุวันส่ง"
    if n < 0:
        return f"เลยมา {-n} วัน"
    return {0: "วันนี้", 1: "พรุ่งนี้"}.get(n, f"อีก {n} วัน")


SALES_GROUPS = (("done", "จัดส่งสำเร็จแล้ว"), ("past", "เลยกำหนดส่ง"), ("week", "ส่งภายใน 7 วัน"), ("later", "ส่งหลังจาก 7 วัน"),
                ("none", "ยังไม่ระบุวันส่ง"))


def sales_group(row, today=None):
    if row.get("delivered"):
        return "done"
    n = days_left(row["current"], today)
    if n is None:
        return "none"
    return "past" if n < 0 else "week" if n <= 7 else "later"


SALES_TILES = (   # (คีย์, ชื่อ, สีตัวเลข, เงื่อนไข)
    ("all", "รอจัดส่งทั้งหมด", "#111827", lambda r, t: not r.get("delivered")),
    ("past", "เลยกำหนดส่ง", "#B91C1C", lambda r, t: sales_group(r, t) == "past"),
    ("week", "ส่งภายใน 7 วัน", "#B45309", lambda r, t: sales_group(r, t) == "week"),
    ("later", "ส่งหลังจาก 7 วัน", "#374151", lambda r, t: sales_group(r, t) == "later"),
    ("none", "ไม่ระบุวันส่ง", "#6B7280", lambda r, t: sales_group(r, t) == "none"),
    ("late", "ของมาไม่ทัน", "#B91C1C", lambda r, t: r["level"] == "late" and not r.get("delivered")),
    ("moved", "เคยเลื่อนวันส่ง", "#1D4ED8", lambda r, t: r["moved"] > 0 and not r.get("delivered")),
    ("done", "จัดส่งสำเร็จแล้ว", "#166534", lambda r, t: bool(r.get("delivered"))),
)
DATE_TILES = ("past", "week", "later", "none")      # รวมกันได้เท่ากับ "รอจัดส่งทั้งหมด"
SALES_CAUTION = ("late", "moved")
PU_CAUTION = ("late", "noc", "supplier")
# ช่องสรุป: คีย์ → (สีกรอบ, พื้นตอนเลือก, ไอคอน)
TILE_LOOK = {"all": ("#CBD5E1", "#EFF6FF", "truck"), "past": ("#DC2626", "#FEF2F2", "warning"),
             "week": ("#F59E0B", "#FFFBEB", "calendar"), "later": ("#64748B", "#F1F5F9", "clock"),
             "none": ("#9CA3AF", "#F3F4F6", "clock"), "done": ("#16A34A", "#F0FDF4", "check")}
PU_TILES = (
    ("all", "รอของทั้งหมด", "#111827", lambda r: True),
    ("late", "ช้ากว่าวันส่งลูกค้า", "#B91C1C", lambda r: r["level"] == "late"),
    ("noc", "ยังไม่ลงวันรับของ", "#B45309", lambda r: not r["values"]["pickup_date"]),
    ("supplier", "ซัพแจ้งล่าช้า", "#B91C1C", lambda r: r["values"]["supplier_status"] == "ล่าช้า"),
)


class _TrackingView(CTkFrame):
    """แถบค้นหา + ตัวเลขสรุป (กดเพื่อกรอง) + กระดานการ์ด ; โหลดข้อมูลเมื่อแท็บถูกเปิดดู"""

    def __init__(self, master, app_container):
        super().__init__(master, fg_color="#F3F4F6")
        self.app_container = app_container
        self.rows = []
        self.tile = "all"
        self.error = None
        self._loaded_at = None
        self.top = CTkFrame(self, fg_color="transparent")
        self.top.pack(fill="x", padx=10, pady=(8, 2))
        self.search_var = tk.StringVar()
        CTkLabel(self.top, text="ค้นหา:").pack(side="left", padx=(0, 6))
        CTkEntry(self.top, textvariable=self.search_var, width=280).pack(side="left")
        self.search_var.trace_add("write", lambda *_: self.render())
        CTkButton(self.top, text="รีเฟรช", width=90, command=self.reload).pack(side="right")
        self.count_lbl = CTkLabel(self.top, text="", text_color="#6B7280")
        self.count_lbl.pack(side="right", padx=10)
        self.board = BoardCanvas(self, on_resize=self.render)
        self.board.pack(fill="both", expand=True, padx=4, pady=(2, 4))
        self.bind("<Map>", self._on_shown)

    def _on_shown(self, _event=None):
        """เปิดแท็บซ้ำภายใน 5 วินาที ไม่โหลดใหม่"""
        if self._loaded_at is None or (datetime.now() - self._loaded_at).total_seconds() > 5:
            self.reload()

    def _check(self, text, variable, command):
        CTkCheckBox(self.top, text=text, variable=variable, command=command).pack(side="left", padx=(14, 0))

    def _matches(self, *values):
        wanted = self.search_var.get().strip().lower()
        return not wanted or wanted in " ".join(str(v or "") for v in values).lower()

    def reload(self):
        self._loaded_at = datetime.now()
        try:
            self.rows = self.load()
            self.error = None
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.rows, self.error = [], f"โหลดข้อมูลไม่สำเร็จ: {e}"
        self.render()

    def render(self):
        bc = self.board
        S = bc.S
        bc.clear()
        x, w = S(8), bc.width - S(16)
        if self.error:
            _, bb = bc.text(x, S(16), self.error, fill="#B91C1C", width=w)
            bc.set_height(bb[3] + S(16))
            return
        bc.set_height(self.draw(x, S(6), w) + S(12))

    def _icon(self, kind, x, y, color):
        """ไอคอนในกรอบ 28x28 มุมซ้ายบน (x, y) — วาดเอง เพราะอีโมจิบน Tk ขึ้นเป็นขาวดำ"""
        bc = self.board
        c = bc.canvas
        p = lambda *v: [x + bc.S(n) if i % 2 == 0 else y + bc.S(n) for i, n in enumerate(v)]
        line = {"fill": color, "width": bc.S(2), "capstyle": "round", "joinstyle": "round"}
        if kind == "truck":
            c.create_rectangle(*p(1, 6, 18, 20), outline=color, width=bc.S(2))
            c.create_line(*p(18, 11, 23, 11, 27, 16, 27, 20, 18, 20), **line)
            for cx in (7, 21):
                c.create_oval(*p(cx - 3, 18, cx + 3, 24), fill="white", outline=color, width=bc.S(2))
        elif kind == "warning":
            c.create_polygon(*p(14, 2, 27, 25, 1, 25), fill=color, outline=color, width=bc.S(2), joinstyle="round")
            c.create_line(*p(14, 10, 14, 17), fill="white", width=bc.S(3), capstyle="round")
            c.create_oval(*p(12.5, 20, 15.5, 23), fill="white", outline="white")
        elif kind == "calendar":
            c.create_rectangle(*p(2, 5, 26, 26), outline=color, width=bc.S(2))
            c.create_rectangle(*p(2, 5, 26, 11), fill=color, outline=color)
            for cx in (8, 20):
                c.create_line(*p(cx, 1, cx, 7), **line)
            for cx in (7, 13, 19):
                c.create_rectangle(*p(cx, 16, cx + 3, 19), fill=color, outline=color)
        elif kind == "clock":
            c.create_oval(*p(2, 2, 26, 26), fill=color, outline=color)
            c.create_line(*p(14, 8, 14, 14, 19, 17), fill="white", width=bc.S(2), capstyle="round", joinstyle="round")
        else:
            c.create_oval(*p(2, 2, 26, 26), fill=color, outline=color)
            c.create_line(*p(8, 14, 12.5, 18.5, 20, 10), fill="white", width=bc.S(3), capstyle="round", joinstyle="round")

    def _tiles(self, x, y, w, tiles, dates, caution, caution_title):
        """ช่องสรุป: ทั้งหมด | แบ่งตามวันส่ง | กล่องต้องระวัง | สำเร็จแล้ว — กดเพื่อกรอง กดซ้ำกลับเป็นทั้งหมด
        tiles = {คีย์: (ชื่อ, จำนวน, สีตัวเลข)} ; dates / caution = คีย์ของแต่ละส่วน"""
        bc = self.board
        S = bc.S
        done = ("done",) if "done" in tiles else ()
        wide = 0.8 * len(caution) + 0.2                 # ความกว้างกล่องต้องระวัง (เท่าของช่องปกติ)
        singles = 1 + len(dates) + len(done)
        gap, split = S(10), S(26)
        gaps = gap * (singles - 1) + split + gap
        unit = min((w - gaps) / (singles + wide), S(215))
        top, height = y + S(24), S(80)
        bc.text(x + S(2), y + S(2), "ภาพรวม", size=10, bold=True, fill="#4B5563")

        def single(tx, key):
            name, number, color = tiles[key]
            border, tint, icon = TILE_LOOK[key]
            tag, on = f"tile_{key}", key == self.tile
            bc.rrect(tx, top, tx + unit, top + height, r=S(10), fill=tint if on else "white", outline=border,
                     width=S(3) if on else S(1), tags=(tag,))
            bc.text(tx + S(12), top + S(9), self._one_line(name, unit - S(20), 10, True), size=10, bold=True,
                    fill="#1F2937", tags=(tag,))
            bc.text(tx + S(12), top + S(36), str(number), size=20, bold=True,
                    fill=color if number else "#9CA3AF", tags=(tag,))
            before = set(bc.canvas.find_all())
            self._icon(icon, tx + unit - S(40), top + S(40), "#64748B" if key == "all" else border)
            for item in set(bc.canvas.find_all()) - before:
                bc.canvas.addtag_withtag(tag, item)
            bc.tag_click(tag, lambda k=key: self._pick(k))
            return tx + unit

        tx = single(x, "all")
        bc.line(tx + split / 2, y + S(4), tx + split / 2, top + height, fill="#D1D5DB")
        tx += split
        if dates:
            bc.text(tx + S(2), y + S(2), "แบ่งตามวันส่ง", size=10, bold=True, fill="#4B5563")
        for key in dates:
            tx = single(tx, key) + gap

        width = unit * wide
        bc.rrect(tx, top, tx + width, top + height, r=S(10), fill="white", outline="#F59E0B")
        self._icon("warning", tx + S(10), top + S(5), "#F59E0B")
        bc.text(tx + S(44), top + S(10), self._one_line(caution_title, width - S(52), 10, True), size=10, bold=True,
                fill="#1F2937")
        chip_w = (width - S(20) - S(6) * (len(caution) - 1)) / len(caution)
        for i, key in enumerate(caution):
            name, number, color = tiles[key]
            cx, tag, on = tx + S(10) + i * (chip_w + S(6)), f"tile_{key}", key == self.tile
            bc.rrect(cx, top + S(40), cx + chip_w, top + S(70), r=S(8), fill="#FDE68A" if on else "#FFF7ED",
                     outline="#D97706" if on else "#FED7AA", tags=(tag,))
            bc.text(cx + chip_w - S(8), top + S(55), str(number), size=13, bold=True, anchor="e",
                    fill=color if number else "#9CA3AF", tags=(tag,))
            room = chip_w - bc.font(13, True).measure(str(number)) - S(20)
            bc.text(cx + S(8), top + S(55), self._one_line(name, room, 9), size=9, anchor="w", fill="#374151", tags=(tag,))
            bc.tag_click(tag, lambda k=key: self._pick(k))
        tx += width + gap
        for key in done:
            single(tx, key)
        return top + height + S(12)

    def _pick(self, key):
        self.tile = "all" if key == self.tile else key
        self.render()
        self.board.canvas.yview_moveto(0)

    def _button(self, right, y, text, tag, command, color=None):
        """ปุ่มบนการ์ด ชิดขวาที่ right ; คืนตำแหน่งขวาของปุ่มถัดไป"""
        bc = self.board
        S = bc.S
        width = bc.font(10, True).measure(text) + S(26)
        bc.rrect(right - width, y, right, y + S(30), r=S(8), fill=color or "white", outline=color or "#CBD5E1", tags=(tag,))
        bc.text(right - width / 2, y + S(15), text, size=10, bold=True, fill="white" if color else "#1F2937",
                anchor="center", tags=(tag,))
        bc.tag_click(tag, command)
        return right - width - S(8)

    def _one_line(self, text, width, size=10, bold=False):
        """ตัดข้อความให้อยู่บรรทัดเดียว"""
        lines = self.board.wrap_lines(text, self.board.font(size, bold), int(width))
        return lines[0] + ("…" if len(lines) > 1 else "")

    def _empty(self, x, y, w, title, hint):
        bc = self.board
        S = bc.S
        bc.rrect(x, y, x + w, y + S(110), r=S(12), fill="white", outline="#E5E7EB")
        bc.text(x + w / 2, y + S(30), title, size=13, bold=True, fill="#374151", anchor="n")
        bc.text(x + w / 2, y + S(64), hint, size=10, fill="#6B7280", anchor="n")
        return y + S(110)


class SalesTrackingView(_TrackingView):
    def __init__(self, master, app_container, sale_key=None):
        super().__init__(master, app_container)
        self.role = getattr(app_container, "current_user_role", "") or ""
        self.sale_key = sale_key
        self.mt_var = tk.BooleanVar(value=False)
        self.old_var = tk.BooleanVar(value=False)
        self._check("เฉพาะที่มีของสั่งผลิต", self.mt_var, self.render)
        self._check(f"รวมที่เลยวันส่งเกิน {OLD_DAYS} วัน", self.old_var, self.reload)

    def load(self):
        return load_sales(self.app_container, self.sale_key, self.old_var.get())

    def draw(self, x, y, w):
        bc = self.board
        S = bc.S
        today = date.today()
        rows = [r for r in self.rows
                if (r["mt"] or not self.mt_var.get())
                and self._matches(r["so_number"], r.get("customer_name"), r.get("sale_key"))]
        tiles = {k: (n, sum(f(r, today) for r in rows), c) for k, n, c, f in SALES_TILES}
        y = self._tiles(x, y, w, tiles, [k for k in DATE_TILES if k != "none" or tiles[k][1]], SALES_CAUTION,
                        "ต้องระวัง (รวมในรอจัดส่งแล้ว)")
        test = next(f for k, _n, _c, f in SALES_TILES if k == self.tile)
        shown = [r for r in rows if test(r, today)]
        shown.sort(key=lambda r: (r["current"] or date.max, r["so_number"]))
        if self.tile == "done":
            shown.sort(key=lambda r: r["delivered"], reverse=True)
        self.count_lbl.configure(text=f"แสดง {len(shown)} ใบ")
        if not shown:
            return self._empty(x, y, w, "ไม่มี SO ในรายการนี้", "ลองกดตัวเลขสรุปอีกครั้งเพื่อดูทั้งหมด หรือลบคำค้นหา")
        drawn = 0
        for key, title in SALES_GROUPS:
            group = [r for r in shown if sales_group(r, today) == key]
            if not group or drawn >= MAX_CARDS:
                continue
            bc.text(x + S(4), y + S(4), f"{title}  ({len(group)})", size=12, bold=True,
                    fill="#B91C1C" if key == "past" else "#111827")
            y += S(32)
            for r in group[:MAX_CARDS - drawn]:
                y = self._card(x, y, w, r, today)
                drawn += 1
        if drawn < len(shown):
            bc.text(x + w / 2, y + S(4), f"และอีก {len(shown) - drawn} ใบ — พิมพ์ค้นหาหรือกดตัวเลขสรุปเพื่อกรอง",
                    size=10, fill="#6B7280", anchor="n")
            y += S(30)
        return y

    def _card(self, x, y, w, r, today):
        import so_overview                  # import ตอนใช้ กันวนกัน
        bc = self.board
        S = bc.S
        so = r["so_number"]
        n = days_left(r["current"], today)
        sent = r.get("delivered")
        outcome = delivery_outcome(sent, r["current"]) if sent else None
        stripe, back, fore = LEVEL_STYLE[outcome[0] if sent else r["level"]]
        moves = [] if sent else r.get("pu_moves") or []
        height = S(90) if moves else S(68)
        tag = f"so_{so}"
        bc.rrect(x, y, x + w, y + height, r=S(10), fill="white", outline="#E5E7EB", tags=(tag,))
        bc.rect(x + S(2), y + S(10), x + S(7), y + height - S(10), fill=stripe, tags=(tag,))
        # วันส่ง (ส่งแล้ว = แสดงวันส่งจริง)
        bc.text(x + S(20), y + S(9), po_delivery.th_date(sent or r["current"]), size=14, bold=True, tags=(tag,))
        if sent:
            bc.badge(x + S(20), y + S(38), outcome[1], back, fore, size=9, tags=(tag,))
        else:
            bc.text(x + S(20), y + S(40), days_text(n) + (f" · {r['time']} น." if r["time"] else ""), size=9, bold=True,
                fill="#B91C1C" if n is not None and n < 0 else "#B45309" if n is not None and n <= 7 else "#6B7280", tags=(tag,))
        if moves:                                           # จัดซื้อเคยเลื่อน: บอกครั้งล่าสุดพร้อมเหตุผล
            last = moves[-1]
            text = (f"จัดซื้อเลื่อน{last['text']} · {last['reason'] or 'ไม่ได้ระบุเหตุผล'} ({last['changed_at']:%d/%m})"
                    + (f"  · เลื่อนมาแล้ว {len(moves)} ครั้ง" if len(moves) > 1 else ""))
            bc.text(x + w * 0.12, y + S(66), self._one_line(text, w * 0.62, 9, True), size=9, bold=True,
                    fill="#B45309", tags=(tag,))
        # SO / ลูกค้า
        cx, cw = x + w * 0.12, w * 0.27
        bc.text(cx, y + S(11), so, size=11, bold=True, tags=(tag,))
        customer = clean_text(r.get("customer_name")) or "-"
        if self.sale_key is None:
            customer += f"  ·  เซลส์ {r.get('sale_key') or '-'}"
        bc.text(cx, y + S(40), self._one_line(customer, cw, 9), size=9, fill="#6B7280", tags=(tag,))
        # สถานะงาน / การเลื่อน
        sx = x + w * 0.41
        bc.text(sx, y + S(11), so_overview.STATUS_TH.get(r["status"], r["status"] or "-"), size=10, fill="#374151", tags=(tag,))
        if sent:
            note, color = f"วันนัด {po_delivery.th_date(r['current'])}", "#6B7280"
            if r["moved"]:
                note += f" · เลื่อน {r['moved']} ครั้ง"
        elif r["moved"]:
            note, color = f"เลื่อนแล้ว {r['moved']} ครั้ง · วันแรก {po_delivery.th_date(r['first'])}", "#1D4ED8"
        elif r.get("requested_date") is not None:
            note, color = ("ต้องตรงวัน" if not r["flex"] else f"เลื่อนได้ {r['flex']} วัน"), "#6B7280"
        else:
            note, color = "", "#6B7280"
        bc.text(sx, y + S(40), note, size=9, fill=color, tags=(tag,))
        # ของสั่งผลิต
        mx = x + w * 0.60
        if r["mt"] and not sent:
            latest = po_delivery.th_date(r["latest"][0], r["latest"][1] or None) if r["latest"] else "ยังไม่ลง"
            bc.text(mx, y + S(11), f"รับของ: {latest}", size=10, tags=(tag,))
            bc.badge(mx, y + S(37), r["result"], back, fore, size=9, tags=(tag,))
        elif not sent:
            bc.text(mx, y + S(25), "ไม่มีของสั่งผลิต", size=9, fill="#9CA3AF", tags=(tag,))
        bc.tag_click(tag, lambda: self._detail(r))
        right = x + w - S(14)
        user = self.app_container.current_user_key
        if can_confirm(self.role, user, r.get("sale_key"), r["status"]):
            if sent:
                right = self._button(right, y + S(19), "ยกเลิกส่งแล้ว", f"undo_{so}", lambda: self._undo(r))
            else:
                right = self._button(right, y + S(19), "ส่งแล้ว", f"sent_{so}", lambda: self._confirm(r), "#16A34A")
        if not sent and can_reschedule(self.role, user, r.get("sale_key"), r["status"]):
            right = self._button(right, y + S(19), "เลื่อนวันส่ง", f"move_{so}", lambda: self._reschedule(r), "#D97706")
        if r["moved"] or r.get("pu_moves"):
            self._button(right, y + S(19), "ประวัติ", f"log_{so}", lambda: self._history(r))
        return y + height + S(8)

    def _detail(self, row):
        import so_overview                  # import ตอนใช้ กันวนกัน
        so_overview.SODetailWindow(self, self.app_container, row["so_number"], on_change=self.reload)

    def _confirm(self, row):
        DeliveredWindow(self.winfo_toplevel(), self.app_container, row, on_saved=self.reload)

    def _undo(self, row):
        if undo_delivered(self.app_container, row["so_number"], self.winfo_toplevel()):
            self.reload()

    def _reschedule(self, row):
        RescheduleWindow(self.winfo_toplevel(), self.app_container, row, on_saved=self.reload)

    def _history(self, row):
        parent = self.winfo_toplevel()
        try:
            lines = history_lines(self.app_container, row["so_number"])
        except Exception as e:
            messagebox.showerror("Error", f"โหลดประวัติไม่สำเร็จ: {e}", parent=parent)
            return
        messagebox.showinfo(f"ประวัติการเลื่อน {row['so_number']}",
                            "\n\n".join(lines[-8:]) or "ยังไม่เคยเลื่อน", parent=parent)


class PurchasingTrackingView(_TrackingView):
    def __init__(self, master, app_container):
        super().__init__(master, app_container)
        self.mine_var = tk.BooleanVar(value=False)
        self.done_var = tk.BooleanVar(value=False)
        self._check("เฉพาะ PO ของฉัน", self.mine_var, self.render)
        self._check("รวมที่รับของแล้ว", self.done_var, self.render)

    def load(self):
        return load_purchasing(self.app_container)

    def draw(self, x, y, w):
        bc = self.board
        S = bc.S
        user = getattr(self.app_container, "current_user_key", None)
        rows = [r for r in self.rows
                if (not self.mine_var.get() or r.get("po_user") == user)
                and (self.done_var.get() or r["values"]["supplier_status"] != "รับของแล้ว")
                and self._matches(r.get("supplier_name"), r["po_number"], r["so_number"], r.get("product_code"),
                                  r.get("product_name"), r.get("customer_name"))]
        tiles = {k: (n, sum(f(r) for r in rows), c) for k, n, c, f in PU_TILES}
        y = self._tiles(x, y, w, tiles, [], PU_CAUTION, "ต้องระวัง (รวมในรอของแล้ว)")
        test = next(f for k, _n, _c, f in PU_TILES if k == self.tile)
        groups = {}
        for r in filter(test, rows):
            groups.setdefault(clean_text(r.get("supplier_name")) or "(ไม่ระบุซัพ)", []).append(r)
        total = sum(map(len, groups.values()))
        self.count_lbl.configure(text=f"{total} รายการ · {len(groups)} ซัพ")
        if not groups:
            return self._empty(x, y, w, "ยังไม่มีสินค้าสั่งผลิตในรายการนี้",
                               "รายการจะขึ้นเมื่อบันทึก PO ที่ตั้งสถานะสินค้าเป็น MT")
        order = lambda r: (LEVEL_ORDER[r["level"]], r["current"] or date.max)
        drawn = 0
        for supplier, items in sorted(groups.items(), key=lambda g: (min(map(order, g[1])), g[0])):
            if drawn >= MAX_CARDS:
                bc.text(x + w / 2, y + S(4), f"และอีก {total - drawn} รายการ — พิมพ์ค้นหาเพื่อกรอง",
                        size=10, fill="#6B7280", anchor="n")
                return y + S(30)
            late = sum(r["level"] == "late" for r in items)
            bg = bc.rrect(x, y, x + w, y + 10, r=S(12), fill="white", outline="#E5E7EB")
            bc.text(x + S(16), y + S(12), supplier, size=13, bold=True)
            bc.badge(x + w - S(16), y + S(12), f"{len(items)} รายการ" + (f" · ช้า {late}" if late else ""),
                     "#FEE2E2" if late else "#EEF2FF", "#B91C1C" if late else "#1E3A8A", anchor="ne")
            cy = y + S(44)
            for r in sorted(items, key=order):
                cy = self._row(x, cy, w, r, drawn)
                drawn += 1
            bc.set_rrect(bg, x, y, x + w, cy + S(6), r=S(12))
            y = cy + S(16)
        return y

    def _row(self, x, y, w, r, index):
        bc = self.board
        S = bc.S
        v = r["values"]
        stripe, back, fore = LEVEL_STYLE[r["level"]]
        height, tag = S(62), f"item_{index}"
        bc.line(x + S(12), y, x + w - S(12), y)
        bc.rect(x + S(12), y + S(10), x + S(17), y + height - S(10), fill=stripe, tags=(tag,))
        name = f"{r.get('product_code') or '-'}  {clean_text(r.get('product_name')) or ''}  × {r['quantity']:,.0f}"
        bc.text(x + S(28), y + S(10), self._one_line(name, w * 0.30, 10, True), size=10, bold=True, tags=(tag,))
        ref = f"{r['po_number']} · {r['so_number']} · เซลส์ {r.get('sale_key') or '-'}"
        bc.text(x + S(28), y + S(36), self._one_line(ref, w * 0.30, 9), size=9, fill="#6B7280", tags=(tag,))
        for fraction, head, value in ((0.34, "ผลิตเสร็จ", po_delivery.th_date(v["ready_date"], v["ready_time"])),
                                      (0.45, "รับของ", po_delivery.th_date(v["pickup_date"], v["pickup_time"])),
                                      (0.56, "ส่งลูกค้า", po_delivery.th_date(r["current"], r["time"] or None))):
            bc.text(x + w * fraction, y + S(10), head, size=9, fill="#6B7280", tags=(tag,))
            bc.text(x + w * fraction, y + S(32), value, size=11, bold=value != "-", tags=(tag,))
        bc.text(x + w * 0.68, y + S(10), v["supplier_status"] or "ยังไม่มีสถานะ", size=10,
                fill="#B91C1C" if v["supplier_status"] == "ล่าช้า" else "#374151", tags=(tag,))
        if r["level"]:
            bc.badge(x + w * 0.68, y + S(33), r["result"], back, fore, size=9, tags=(tag,))
        bc.tag_click(tag, lambda: self._open(r["po_id"]))
        self._button(x + w - S(16), y + S(16), "อัปเดตวัน", f"edit_{index}", lambda: self._open(r["po_id"]), "#D97706")
        return y + height

    def _open(self, po_id):
        window = po_delivery.DeliveryUpdateWindow(self.winfo_toplevel(), self.app_container, po_id)

        def closed(e):
            if e.widget is window and self.winfo_exists():
                self.after(100, self.reload)
        window.bind("<Destroy>", closed, add="+")


class DeliveredWindow(CTkToplevel):
    """ยืนยันส่งแล้ว: เลือกวันที่ส่งจริง (ตั้งไว้เป็นวันนี้)"""

    def __init__(self, master, app_container, row, on_saved=None):
        super().__init__(master)
        self.app_container, self.row, self.on_saved = app_container, row, on_saved
        self.title(f"ยืนยันส่งแล้ว {row['so_number']}")
        self.geometry("560x240")
        self.transient(master)
        CTkLabel(self, text=f"{row['so_number']} · {clean_text(row.get('customer_name')) or '-'}",
                 font=CTkFont(size=15, weight="bold"), wraplength=520, justify="left").pack(anchor="w", padx=16, pady=(14, 2))
        CTkLabel(self, text=f"วันนัดส่ง: {po_delivery.th_date(row['current'], row['time'] or None)}",
                 text_color="#6B7280").pack(anchor="w", padx=16)
        line = CTkFrame(self, fg_color="transparent")
        line.pack(anchor="w", padx=16, pady=12)
        CTkLabel(line, text="วันที่ส่งจริง:").pack(side="left", padx=(0, 10))
        self.date_selector = DateSelector(line, allow_empty=True)
        self.date_selector.pack(side="left")
        self.date_selector.set_date(datetime.now())
        bottom = CTkFrame(self, fg_color="transparent")
        bottom.pack(side="bottom", fill="x", padx=16, pady=(0, 14))
        CTkButton(bottom, text="ปิด", width=90, fg_color="gray", command=self.destroy).pack(side="right")
        CTkButton(bottom, text="ยืนยันส่งแล้ว", width=160, fg_color="#16A34A", hover_color="#15803D",
                  command=self._save).pack(side="right", padx=8)
        self.after(150, self._focus)

    def _focus(self):
        if self.winfo_exists():
            self.lift()
            self.focus_force()
            self.grab_set()

    def _save(self):
        day = None if self.date_selector.is_partial() else _day(self.date_selector.get_date())
        if not write(self.app_container, lambda cur: mark_delivered(
                cur, self.row["so_number"], day, self.app_container.current_user_key,
                getattr(self.app_container, "current_user_role", "") or ""), self):
            return
        self.destroy()
        if self.on_saved:
            self.on_saved()


class RescheduleWindow(CTkToplevel):
    def __init__(self, master, app_container, row, on_saved=None):
        super().__init__(master)
        self.app_container, self.row, self.on_saved = app_container, row, on_saved
        self.title(f"เลื่อนวันส่ง {row['so_number']}")
        self.geometry("620x360")
        self.transient(master)
        body = CTkFrame(self)
        body.pack(fill="both", expand=True, padx=12, pady=12)
        body.grid_columnconfigure(1, weight=1)

        CTkLabel(body, text=f"{row['so_number']} · {clean_text(row.get('customer_name')) or '-'}",
                 font=CTkFont(size=15, weight="bold"), wraplength=570, justify="left").grid(
            row=0, column=0, columnspan=2, padx=12, pady=(10, 4), sticky="w")
        info = f"วันส่งตอนนี้: {po_delivery.th_date(row['current'], row['time'] or None)}"
        if row["latest"]:
            info += f"   ·   ของมาช้าสุด: {po_delivery.th_date(row['latest'][0], row['latest'][1] or None)}"
        CTkLabel(body, text=info, text_color="#B45309").grid(row=1, column=0, columnspan=2, padx=12, sticky="w")

        CTkLabel(body, text="วันส่งใหม่:").grid(row=2, column=0, padx=12, pady=8, sticky="w")
        self.date_selector = DateSelector(body, allow_empty=True)
        self.date_selector.grid(row=2, column=1, sticky="w", pady=8)
        if row["current"]:
            self.date_selector.set_date(datetime.combine(row["current"], datetime.min.time()))

        CTkLabel(body, text="เวลา:").grid(row=3, column=0, padx=12, pady=4, sticky="w")
        self.time_var = tk.StringVar(value=row["time"])
        entry = CTkEntry(body, textvariable=self.time_var, width=80, justify="center")
        entry.grid(row=3, column=1, sticky="w", pady=4)
        for event in ("<FocusOut>", "<Return>"):
            entry.bind(event, lambda _e: self.time_var.set(po_delivery._normalize_time(self.time_var.get())))

        CTkLabel(body, text="เหตุผล: *").grid(row=4, column=0, padx=12, pady=8, sticky="w")
        self.reason_entry = CTkEntry(body, width=420, placeholder_text="เช่น ซัพผลิตช้า / ลูกค้าขอเลื่อน")
        self.reason_entry.grid(row=4, column=1, sticky="w", pady=8)
        CTkLabel(body, text="กรุณายืนยันกับลูกค้าก่อน · รอบค่าคอมไม่เปลี่ยนตาม", text_color="#6B7280",
                 font=CTkFont(size=12)).grid(row=5, column=0, columnspan=2, padx=12, sticky="w")

        bottom = CTkFrame(self, fg_color="transparent")
        bottom.pack(fill="x", padx=12, pady=(0, 12))
        CTkButton(bottom, text="ปิด", width=90, fg_color="gray", command=self.destroy).pack(side="right")
        CTkButton(bottom, text="💾 บันทึกการเลื่อน", width=160, fg_color="#16A34A", hover_color="#15803D",
                  command=self._save).pack(side="right", padx=8)
        self.after(150, self._focus)

    def _focus(self):
        if self.winfo_exists():
            self.lift()
            self.focus_force()
            self.grab_set()

    def _save(self):
        if self.date_selector.is_partial():
            messagebox.showwarning("ข้อมูลไม่ครบ", "กรุณาเลือกวันส่งใหม่ให้ครบ (วัน เดือน ปี)", parent=self)
            return
        new_day = _day(self.date_selector.get_date())
        new_time = po_delivery._normalize_time(self.time_var.get())
        conn = self.app_container.get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
                reschedule(cur, self.row["so_number"], new_day, new_time, self.reason_entry.get(),
                           self.app_container.current_user_key,
                           getattr(self.app_container, "current_user_role", "") or "")
            conn.commit()
        except ValueError as e:
            conn.rollback()
            messagebox.showwarning("เลื่อนไม่ได้", str(e), parent=self)
            return
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Error", f"บันทึกไม่สำเร็จ: {e}", parent=self)
            return
        finally:
            self.app_container.release_connection(conn)
        messagebox.showinfo("สำเร็จ", "เลื่อนวันส่งแล้ว", parent=self)
        self.destroy()
        if self.on_saved:
            self.on_saved()
