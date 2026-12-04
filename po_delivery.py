"""วันของ (Delivery Promise B/C) ของรายการสั่งผลิต (MT) ใน PO — แยกตาม SKU

เก็บในตารางของตัวเอง ผูกกับ (po_id, item_key) ไม่ผูกกับแถวใน purchase_order_items
เพราะหน้าเปิด PO ลบรายการสินค้าแล้วเพิ่มใหม่ทุกครั้งที่บันทึกซ้ำ
"""
import re
import tkinter as tk
from datetime import date, datetime
from tkinter import messagebox

import pandas as pd
import psycopg2.extras
from customtkinter import (CTkToplevel, CTkFrame, CTkLabel, CTkButton, CTkEntry, CTkFont, CTkOptionMenu,
                           CTkScrollableFrame)

from custom_widgets import DateSelector

NO_STATUS = "-"
SUPPLIER_STATUSES = ("รอซัพยืนยัน", "ยืนยันแล้ว", "กำลังผลิต", "ผลิตเสร็จ", "รับของแล้ว", "ล่าช้า")
EDIT_ROLES = ("Purchasing Staff", "Purchasing Manager", "Director")
FIELDS = ("ready_date", "ready_time", "pickup_date", "pickup_time", "supplier_status")
FIELD_TH = {"ready_date": "B วันผลิตเสร็จ", "ready_time": "B เวลา", "pickup_date": "C วันรับของ",
            "pickup_time": "C เวลา", "supplier_status": "สถานะซัพ"}


# ----------------------------------------------------------------------------- ฟังก์ชันล้วน (มีเทสต์)
def item_key(product_code, product_name):
    return (str(product_code or "").strip() or str(product_name or "").strip()).upper()


def _blank(value):
    return value is None or (not isinstance(value, str) and pd.isna(value)) or value == ""


def clean(values):
    """ค่าว่างทุกแบบ → None ; วันที่ → "YYYY-MM-DD" """
    out = {}
    for field in FIELDS:
        value = values.get(field)
        if _blank(value) or value == NO_STATUS:
            value = None
        elif field.endswith("_date"):
            value = str(value)[:10]
        else:
            value = str(value).strip() or None
        out[field] = value
    return out


def validate(values):
    """ข้อความผิดพลาดของ 1 รายการ (ผ่าน = None) — กติกา B ≤ C ; เวลาไม่บังคับ"""
    v = clean(values)
    for prefix, name in (("ready", "B ผลิตเสร็จ"), ("pickup", "C รับของ")):
        time = v[f"{prefix}_time"]
        if time and not re.fullmatch(r"([01]\d|2[0-3]):[0-5]\d", time):
            return f"เวลา {name} '{time}' ไม่ถูกต้อง (ตัวอย่าง 07:00, 13:30)"
        if time and not v[f"{prefix}_date"]:
            return f"{name} มีเวลาแต่ยังไม่ได้ใส่วันที่"
    if v["ready_date"] and v["pickup_date"]:
        late = v["ready_date"] > v["pickup_date"] or (
            v["ready_date"] == v["pickup_date"] and v["ready_time"] and v["pickup_time"]
            and v["ready_time"] > v["pickup_time"])
        if late:
            return "B ผลิตเสร็จ ต้องไม่ช้ากว่า C รับของ"
    return None


def diff(old, new):
    """[(ช่อง, ค่าเดิม, ค่าใหม่)] เฉพาะที่เปลี่ยน"""
    a, b = clean(old), clean(new)
    return [(f, a[f], b[f]) for f in FIELDS if a[f] != b[f]]


def needs_reason(changes):
    """เลื่อน/ลบวันที่เคยลงไว้แล้ว ต้องใส่เหตุผล (ลงครั้งแรกไม่ต้อง)"""
    return any(field.endswith(("_date", "_time")) and old is not None for field, old, _new in changes)


def latest_pickup(items, prefix="pickup"):
    """(C ที่ช้าที่สุดของรายการทั้งหมด หรือ None, จำนวนรายการที่ยังไม่มี C) — วันของพร้อมทั้ง SO
    prefix="ready" ใช้หา B ที่ช้าที่สุดแบบเดียวกัน"""
    pairs = [(clean(i)[f"{prefix}_date"], clean(i)[f"{prefix}_time"] or "") for i in items]
    known = [p for p in pairs if p[0]]
    return (max(known) if known else None), len(pairs) - len(known)


def lateness(requested_date, requested_time, flex_days, pickup, missing=0):
    """เทียบ C กับ A → (ระดับ "late" / "tight" / "ok" / "unknown", ข้อความ) ; ไม่มี A = None
    pickup = ("YYYY-MM-DD", "HH:MM" หรือ "") ของรายการที่รับช้าที่สุด ; missing = จำนวนรายการที่ยังไม่ลง C"""
    if _blank(requested_date):
        return None
    if not pickup:
        return "unknown", "ยังไม่มีวันรับของ จึงยังบอกไม่ได้ว่าทันหรือไม่"
    flex = 0 if _blank(flex_days) else int(flex_days)
    days = (date.fromisoformat(pickup[0]) - pd.Timestamp(requested_date).date()).days
    time = requested_time if isinstance(requested_time, str) else ""
    if days > flex:
        return "late", f"รับของช้ากว่าวันส่ง {days} วัน" + (f" (เลื่อนได้ {flex} วัน)" if flex else "")
    if days > 0:
        return "tight", f"รับของช้ากว่าวันส่ง {days} วัน ยังอยู่ในช่วงที่เลื่อนได้ {flex} วัน"
    if days == 0 and time and pickup[1] and pickup[1] > time:
        return ("tight" if flex else "late"), f"รับของ {pickup[1]} น. หลังเวลานัดส่ง ({time} น.) ในวันเดียวกัน"
    if missing:                    # รายการที่รู้แล้วยังทัน แต่ที่เหลืออาจช้า
        return "unknown", f"ยังไม่ลงวันรับของ {missing} รายการ จึงยังสรุปไม่ได้"
    if days == 0:
        return "tight", "รับของวันเดียวกับวันส่ง เวลากระชั้น"
    return "ok", f"รับของก่อนวันส่ง {-days} วัน"


def th_date(value, time=None):
    if _blank(value):
        return "-"
    d = pd.Timestamp(value)
    text = f"{d.day:02d}/{d.month:02d}/{(d.year + 543) % 100:02d}"
    return f"{text} {time}" if time else text


# ----------------------------------------------------------------------------- โหลด / บันทึก
_SQL_ITEMS = """
    SELECT p.id AS po_id, p.po_number, p.so_number, p.supplier_name, p.user_key AS po_user, i.product_code, i.product_name, i.quantity
    FROM purchase_order_items i JOIN purchase_orders p ON p.id = i.purchase_order_id
    WHERE UPPER(TRIM(i.status)) = 'MT' AND {where}
      AND p.status NOT IN ('Cancelled', 'Cancelled by PU', 'Rejected', 'Rejected by SM')
    ORDER BY p.id, i.id
"""


def _items(cur, where, params):
    """รายการ MT (SKU ซ้ำในใบเดียวกันรวมเป็นแถวเดียว) พร้อมค่าวันของที่บันทึกไว้"""
    cur.execute(_SQL_ITEMS.format(where=where), params)
    items = {}
    for r in cur.fetchall():
        key = (r["po_id"], item_key(r["product_code"], r["product_name"]))
        if key in items:
            items[key]["quantity"] += float(r["quantity"] or 0)
        else:
            items[key] = dict(r, item_key=key[1], quantity=float(r["quantity"] or 0))
    if not items:
        return []
    cur.execute("SELECT * FROM po_item_delivery WHERE po_id = ANY(%s)", (list({k[0] for k in items}),))
    saved = {(r["po_id"], r["item_key"]): dict(r) for r in cur.fetchall()}
    out = []
    for key, item in items.items():
        row = saved.get(key, {})
        item.update({f: row.get(f) for f in FIELDS + ("checked_at", "checked_by")})
        out.append(item)
    return out


def items_for(cur, so_numbers=None):
    """รายการ MT ของ SO ที่ระบุ (None = ทุกใบ) — cur ต้องคืนแถวแบบ dict"""
    if so_numbers is None:
        return _items(cur, "p.so_number IS NOT NULL", ())
    return _items(cur, "p.so_number = ANY(%s)", ([str(s) for s in so_numbers],))


def notify_sales(cur, po_id, changed, user_key):
    """แจ้งเซลส์เจ้าของ SO เมื่อจัดซื้อเลื่อน/ลบวันที่เคยลงไว้ หรือสถานะเป็น "ล่าช้า"
    changed = [(ชื่อรายการ, [(ช่อง, เดิม, ใหม่)])] ; ผู้เรียกเป็นคน commit"""
    parts = []
    for label, changes in changed:
        moved = [f"{FIELD_TH[f]} {th_date(old) if f.endswith('_date') else old} → "
                 f"{(th_date(new) if f.endswith('_date') else new) or '-'}"
                 for f, old, new in changes if f.endswith(("_date", "_time")) and old is not None]
        if any(f == "supplier_status" and new == "ล่าช้า" for f, _old, new in changes):
            moved.append("ซัพแจ้งล่าช้า")
        if moved:
            parts.append(f"{label}: " + ", ".join(moved))
    if not parts:
        return
    cur.execute("""
        INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id)
        SELECT c.sale_key, 'จัดซื้อเลื่อนวันของ ' || p.so_number || ' (' || p.po_number || ') ' || %s, FALSE, p.id
        FROM purchase_orders p JOIN commissions c ON c.so_number = p.so_number AND c.is_active = 1
        WHERE p.id = %s AND COALESCE(c.sale_key, '') NOT IN ('', %s)
        ORDER BY c.id DESC LIMIT 1
    """, (" | ".join(parts)[:300], int(po_id), user_key or ""))


def load(app_container, po_id):
    """(รายการ MT ของ PO ใบนี้, รายการ MT ของทุก PO ใน SO เดียวกัน)"""
    conn = app_container.get_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            mine = _items(cur, "p.id = %s", (int(po_id),))
            so = mine[0]["so_number"] if mine else None
            return mine, (_items(cur, "p.so_number = %s", (so,)) if so else mine)
    finally:
        conn.rollback()
        app_container.release_connection(conn)


def load_so(app_container, so_number):
    """รายการ MT ของทุก PO ใน SO พร้อมวัน B/C"""
    conn = app_container.get_connection()
    try:
        with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cur:
            return _items(cur, "p.so_number = %s", (str(so_number),))
    finally:
        conn.rollback()
        app_container.release_connection(conn)


def has_mt_items(app_container, po_id):
    conn = app_container.get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM purchase_order_items WHERE purchase_order_id = %s "
                        "AND UPPER(TRIM(status)) = 'MT' LIMIT 1", (int(po_id),))
            return cur.fetchone() is not None
    finally:
        conn.rollback()
        app_container.release_connection(conn)


def save(cur, item, values, user_key, reason=""):
    """บันทึก 1 รายการ + ประวัติช่องที่เปลี่ยน + ลงเวลาเช็คล่าสุด — ผู้เรียกเป็นคน commit"""
    new = clean(values)
    changes = diff(item, new)
    cur.execute(f"""
        INSERT INTO po_item_delivery (po_id, item_key, product_code, product_name, {", ".join(FIELDS)},
                                      checked_at, checked_by)
        VALUES (%s, %s, %s, %s, {", ".join(["%s"] * len(FIELDS))}, NOW(), %s)
        ON CONFLICT (po_id, item_key) DO UPDATE SET
            {", ".join(f"{f} = EXCLUDED.{f}" for f in FIELDS)},
            product_code = EXCLUDED.product_code, product_name = EXCLUDED.product_name,
            checked_at = NOW(), checked_by = EXCLUDED.checked_by
    """, [item["po_id"], item["item_key"], item.get("product_code"), item.get("product_name")]
         + [new[f] for f in FIELDS] + [user_key])
    for field, old, value in changes:
        cur.execute("INSERT INTO po_item_delivery_log (po_id, item_key, field, old_value, new_value, reason, changed_by) "
                    "VALUES (%s, %s, %s, %s, %s, %s, %s)",
                    (item["po_id"], item["item_key"], field, old, value, reason or None, user_key))
    return changes


# ----------------------------------------------------------------------------- จากหน้าเปิด PO
def merge_form_rows(entries):
    """รวมแถวฟอร์มที่เป็น SKU เดียวกันให้เหลือรายการเดียว → (list, ข้อความผิดพลาด)
    entry = {"item_key", "product_code", "product_name", "values", "loaded", "loaded_key", "reason"}"""
    merged = {}
    for e in entries:
        values = clean(e["values"])
        error = validate(values)
        if error:
            return [], f"{e.get('product_code') or e.get('product_name')}: {error}"
        e = dict(e, values=values)
        # แถวที่ผู้ใช้ไม่ได้แตะ ไม่ต้องเขียน (กันค่าเก่าในฟอร์มไปทับที่อัปเดตจากหน้า PO)
        e["changed"] = bool(diff(e.get("loaded") or {}, values)) or (
            e.get("loaded_key") not in (None, e["item_key"]) and any(values.values()))
        other = merged.get(e["item_key"])
        if other is None or (e["changed"] and not other["changed"]):
            merged[e["item_key"]] = e
        elif e["changed"] and diff(other["values"], values):
            return [], f"{e.get('product_code') or e.get('product_name')}: สินค้ารหัสเดียวกันหลายบรรทัด ต้องลงวันและสถานะให้ตรงกัน"
    return [e for e in merged.values() if e["changed"]], None


def load_saved(cur, po_id):
    """ค่าที่บันทึกไว้ของ PO ใบหนึ่ง: {item_key: dict} — cur ต้องคืนแถวแบบ dict"""
    cur.execute("SELECT * FROM po_item_delivery WHERE po_id = %s", (int(po_id),))
    return {r["item_key"]: dict(r) for r in cur.fetchall()}


def save_from_form(cur, po_id, entries, user_key):
    """บันทึกใน transaction เดียวกับ PO ; เลื่อน/ลบวันที่เคยลงไว้โดยไม่มีเหตุผล = ValueError (PO ไม่ถูกบันทึก)"""
    saved = load_saved(cur, po_id)
    changed = []
    for e in entries:
        old = saved.get(e["item_key"], {})
        changes = diff(old, e["values"])
        if not changes:
            continue
        label = e.get("product_code") or e.get("product_name")
        if needs_reason(changes) and not e.get("reason"):
            raise ValueError(f"{label}: เปลี่ยนวันที่เคยลงไว้ ต้องใส่เหตุผลที่เลื่อน")
        item = dict(old, po_id=po_id, item_key=e["item_key"], product_code=e.get("product_code"),
                    product_name=e.get("product_name"))
        changed.append((label, save(cur, item, e["values"], user_key, e.get("reason") or "")))
    notify_sales(cur, po_id, changed, user_key)


class InlineDeliveryRow(CTkFrame):
    """แถวใต้รายการสินค้า MT ในหน้าเปิด PO: B ผลิตเสร็จ / C รับของ / สถานะซัพ (/ เหตุผลเมื่อแก้วันเดิม)"""

    def __init__(self, master, dropdown_style=None):
        super().__init__(master, fg_color="#F3E8FF", border_width=1, border_color="#D8B4FE")
        style = dropdown_style or {}
        self.loaded, self.loaded_key = {}, None
        self.dates = {}
        for prefix, label in (("ready", "↳ B ผลิตเสร็จ:"), ("pickup", "C รับของ:")):
            CTkLabel(self, text=label, text_color="#6B21A8", font=CTkFont(weight="bold")).pack(
                side="left", padx=(14, 6), pady=4)
            selector = DateSelector(self, dropdown_style=style, allow_empty=True)
            selector.pack(side="left", pady=4)
            var = tk.StringVar()
            entry = CTkEntry(self, textvariable=var, width=62, justify="center")
            entry.pack(side="left", padx=(6, 2))
            for event in ("<FocusOut>", "<Return>"):
                entry.bind(event, lambda _e, v=var: v.set(_normalize_time(v.get())))
            CTkLabel(self, text="น.", text_color="gray45").pack(side="left")
            self.dates[prefix] = (selector, var)
        CTkLabel(self, text="สถานะซัพ:", text_color="#6B21A8", font=CTkFont(weight="bold")).pack(side="left", padx=(18, 6))
        self.status_var = tk.StringVar(value=NO_STATUS)
        CTkOptionMenu(self, variable=self.status_var, values=[NO_STATUS, *SUPPLIER_STATUSES], width=140, **style).pack(side="left")
        self.reason_entry = CTkEntry(self, width=200, placeholder_text="เหตุผลที่เลื่อนวัน")

    def set_values(self, item_key_, row):
        """เติมค่าที่บันทึกไว้ (ตอนเปิด PO เดิมมาแก้)"""
        self.loaded, self.loaded_key = clean(row), item_key_
        for prefix, (selector, var) in self.dates.items():
            day = self.loaded[f"{prefix}_date"]
            selector.set_date(datetime.strptime(day, "%Y-%m-%d") if day else None)
            var.set(self.loaded[f"{prefix}_time"] or "")
        self.status_var.set(self.loaded["supplier_status"] or NO_STATUS)
        if self.loaded["ready_date"] or self.loaded["pickup_date"]:
            self.reason_entry.pack(side="left", padx=(12, 8))

    def values(self):
        out = {"supplier_status": self.status_var.get()}
        for prefix, (selector, var) in self.dates.items():
            if selector.is_partial():
                raise ValueError("กรุณาเลือกวันที่ B/C ให้ครบ (วัน เดือน ปี)")
            out[f"{prefix}_date"] = selector.get_date()
            out[f"{prefix}_time"] = _normalize_time(var.get())
        return out

    def reason(self):
        return self.reason_entry.get().strip()


# ----------------------------------------------------------------------------- หน้าต่างอัปเดต
def _normalize_time(text):
    from commission_app import CommissionApp            # import ตอนใช้ กันวนกัน
    return CommissionApp._normalize_time(text) or ""


class DeliveryUpdateWindow(CTkToplevel):
    def __init__(self, master, app_container, po_id):
        super().__init__(master)
        self.app_container = app_container
        self.po_id = po_id
        self.can_edit = (getattr(app_container, "current_user_role", "") or "") in EDIT_ROLES
        self.title("📅 อัปเดตวันของ — สินค้าสั่งผลิต (MT)")
        self.geometry("920x640")
        self.transient(master)
        self.body = CTkScrollableFrame(self)
        self.body.pack(fill="both", expand=True, padx=10, pady=(10, 6))

        bottom = CTkFrame(self, fg_color="transparent")
        bottom.pack(fill="x", padx=10, pady=(0, 10))
        CTkButton(bottom, text="ปิด", width=90, fg_color="gray", command=self.destroy).pack(side="right")
        if self.can_edit:
            CTkLabel(bottom, text="เหตุผลที่เลื่อน:").pack(side="left")
            self.reason_entry = CTkEntry(bottom, width=300, placeholder_text="ต้องกรอกเมื่อเปลี่ยนวันที่เคยลงไว้")
            self.reason_entry.pack(side="left", padx=8)
            CTkButton(bottom, text="💾 บันทึก", width=120, fg_color="#16A34A", hover_color="#15803D",
                      command=self._save).pack(side="left")
            CTkButton(bottom, text="✓ เช็คแล้ว ไม่เปลี่ยน", width=160, command=self._checked_only).pack(side="left", padx=8)
        self.rows = []
        self._build()
        self.after(150, self._focus)

    def _focus(self):
        if self.winfo_exists():
            self.lift()
            self.focus_force()
            self.grab_set()

    def _build(self):
        for child in self.body.winfo_children():
            child.destroy()
        self.rows = []
        try:
            items, so_items = load(self.app_container, self.po_id)
        except Exception as e:
            CTkLabel(self.body, text=f"โหลดข้อมูลไม่สำเร็จ: {e}", text_color="#B91C1C", wraplength=840).pack(pady=20)
            return
        if not items:
            CTkLabel(self.body, text="PO ใบนี้ไม่มีรายการสถานะ MT").pack(pady=20)
            return
        head = items[0]
        CTkLabel(self.body, text=f"{head['po_number']} · SO {head['so_number']} · {head['supplier_name'] or '-'}",
                 font=CTkFont(size=16, weight="bold")).pack(anchor="w", padx=6)
        latest, missing = latest_pickup(so_items)
        text = "วันของพร้อมทั้ง SO (C ที่ช้าที่สุด): " + (th_date(*latest) if latest else "ยังไม่มี")
        if missing:
            text += f" · ยังไม่ลง C อีก {missing} รายการ"
        CTkLabel(self.body, text=text, text_color="#B45309" if missing else "#166534").pack(anchor="w", padx=6, pady=(0, 6))
        for item in items:
            self._card(item)

    def _card(self, item):
        card = CTkFrame(self.body, border_width=1, border_color="#D8B4FE")
        card.pack(fill="x", padx=4, pady=5)
        card.grid_columnconfigure(1, weight=1)
        name = f"{item.get('product_code') or '-'}  {item.get('product_name') or ''}"
        CTkLabel(card, text=f"{name}  × {item['quantity']:,.2f}", font=CTkFont(size=14, weight="bold"),
                 text_color="#6B21A8", anchor="w", wraplength=830, justify="left").grid(
            row=0, column=0, columnspan=2, padx=12, pady=(8, 2), sticky="w")
        checked = item.get("checked_at")
        CTkLabel(card, text="เช็คล่าสุด: " + (f"{checked:%d/%m %H:%M} โดย {item.get('checked_by') or '-'}"
                                             if checked else "ยังไม่เคย"),
                 font=CTkFont(size=12), text_color="gray45").grid(row=1, column=0, columnspan=2, padx=12, sticky="w")
        current = clean(item)
        widgets = {}
        for r, (prefix, label) in enumerate((("ready", "B ผลิตเสร็จ:"), ("pickup", "C รับของ:")), start=2):
            CTkLabel(card, text=label, width=110, anchor="w").grid(row=r, column=0, padx=12, pady=3, sticky="w")
            day, time = current[f"{prefix}_date"], current[f"{prefix}_time"]
            if not self.can_edit:
                CTkLabel(card, text=th_date(day, time)).grid(row=r, column=1, sticky="w", pady=3)
                continue
            line = CTkFrame(card, fg_color="transparent")
            line.grid(row=r, column=1, sticky="w", pady=3)
            selector = DateSelector(line, allow_empty=True)
            selector.pack(side="left")
            if day:
                selector.set_date(datetime.strptime(day, "%Y-%m-%d"))
            var = tk.StringVar(value=time or "")
            entry = CTkEntry(line, textvariable=var, width=70, justify="center")
            entry.pack(side="left", padx=(12, 4))
            for event in ("<FocusOut>", "<Return>"):
                entry.bind(event, lambda _e, v=var: v.set(_normalize_time(v.get())))
            CTkLabel(line, text="น. (ไม่บังคับ)", font=CTkFont(size=12), text_color="gray45").pack(side="left")
            widgets[prefix] = (selector, var)
        CTkLabel(card, text="สถานะซัพ:", width=110, anchor="w").grid(row=4, column=0, padx=12, pady=(3, 10), sticky="w")
        status = current["supplier_status"] or NO_STATUS
        if self.can_edit:
            widgets["status"] = tk.StringVar(value=status)
            CTkOptionMenu(card, variable=widgets["status"], values=[NO_STATUS, *SUPPLIER_STATUSES], width=180).grid(
                row=4, column=1, sticky="w", pady=(3, 10))
            self.rows.append((item, widgets))
        else:
            CTkLabel(card, text=status).grid(row=4, column=1, sticky="w", pady=(3, 10))

    def _form_values(self, widgets):
        values = {"supplier_status": widgets["status"].get()}
        for prefix in ("ready", "pickup"):
            selector, var = widgets[prefix]
            if selector.is_partial():
                raise ValueError("กรุณาเลือกวันที่ให้ครบ (วัน เดือน ปี)")
            values[f"{prefix}_date"] = selector.get_date()
            values[f"{prefix}_time"] = _normalize_time(var.get())
        return values

    def _write(self, jobs, reason, done_text):
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cur:
                changed = [(item.get("product_code") or item.get("product_name"),
                            save(cur, item, values, self.app_container.current_user_key, reason))
                           for item, values in jobs]
                notify_sales(cur, self.po_id, changed, self.app_container.current_user_key)
            conn.commit()
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Error", f"บันทึกไม่สำเร็จ: {e}", parent=self)
            return
        finally:
            self.app_container.release_connection(conn)
        messagebox.showinfo("สำเร็จ", done_text, parent=self)
        self.reason_entry.delete(0, "end")
        self._build()

    def _save(self):
        jobs, reason_needed = [], False
        for item, widgets in self.rows:
            label = item.get("product_code") or item.get("product_name")
            try:
                values = self._form_values(widgets)
            except ValueError as e:
                messagebox.showwarning("ข้อมูลไม่ครบ", f"{label}: {e}", parent=self)
                return
            changes = diff(item, values)
            if not changes:
                continue
            error = validate(values)
            if error:
                messagebox.showwarning("ข้อมูลไม่ถูกต้อง", f"{label}: {error}", parent=self)
                return
            reason_needed |= needs_reason(changes)
            jobs.append((item, values))
        if not jobs:
            messagebox.showinfo("ไม่มีการเปลี่ยนแปลง", "ยังไม่ได้แก้อะไร ถ้าตามกับซัพแล้วให้กด 'เช็คแล้ว ไม่เปลี่ยน'", parent=self)
            return
        reason = self.reason_entry.get().strip()
        if reason_needed and not reason:
            messagebox.showwarning("ต้องใส่เหตุผล", "มีการเปลี่ยนวันที่เคยลงไว้ กรุณาใส่เหตุผลที่เลื่อน", parent=self)
            return
        self._write(jobs, reason, f"บันทึกแล้ว {len(jobs)} รายการ")

    def _checked_only(self):
        """ตามกับซัพแล้วไม่มีอะไรเปลี่ยน → ลงเวลาเช็คล่าสุดอย่างเดียว (ไม่เอาค่าที่ค้างในฟอร์ม)"""
        if self.rows:
            self._write([(item, item) for item, _w in self.rows], "", "ลงเวลาเช็คล่าสุดแล้ว")
