"""ตารางรายการ SO แบบเต็ม + แผงรายละเอียด SO (DEV-SPEC-RISK-6911-001 หัวข้อ 5.2–5.3) — ดูอย่างเดียว ไม่แก้ข้อมูล

ประเภทงาน: สเปกให้ใช้ช่อง "ประเภทสินค้า" ของ SO แต่ระบบปัจจุบันให้กรอกเฉพาะ SO ที่เป็น Lot โครงการ
SO ทั่วไปจึงเดาจากรหัสคลังของรายการใน PO (คสค.00 = Trade · 02/03/04 = Stock) หรือช่อง Order Pur
"""
import re
import tkinter as tk
from datetime import date
from tkinter import ttk, messagebox, filedialog

import pandas as pd
from customtkinter import CTkToplevel, CTkFrame, CTkLabel, CTkButton, CTkEntry, CTkFont, CTkScrollableFrame

import daily_report_sales as drs
import delivery_tracking
import po_delivery
from canvas_board import clean_text
from daily_report_purchasing import _d_label, UNASSIGNED

MTO, PROJECT, TRADE, MIXED, STOCK, UNKNOWN = "MTO", "โครงการ", "Trade", "ผสม", "Stock", "ไม่ทราบ"
TYPE_ORDER = [MTO, PROJECT, TRADE, MIXED, STOCK, UNKNOWN]          # ลำดับการเรียงบนกระดาน
TYPE_STYLE = {MTO: ("#F3E8FF", "#6B21A8"), PROJECT: ("#DBEAFE", "#1D4ED8"), TRADE: ("#FFEDD5", "#C2410C"),
              MIXED: ("#FEF3C7", "#92400E"), STOCK: ("#DCFCE7", "#166534"), UNKNOWN: ("#E5E7EB", "#4B5563")}
STATUS_TH = {"Pending PU": "รอจัดซื้อรับงาน", "PO In Progress": "อยู่ระหว่างจัดซื้อ", "PO Sent": "เปิด PO สำเร็จ",
             "HR Verified": "HR ตรวจแล้ว", "Paid": "จ่ายค่าคอมแล้ว", "Deferred": "เลื่อนรอบ"}
_DEAD_PO = "('Cancelled', 'Cancelled by PU', 'Rejected', 'Rejected by SM')"


# ----------------------------------------------------------------------------- ฟังก์ชันล้วน (มีเทสต์)
def type_from_choice(value):
    """ค่าที่เซลส์เลือกในช่อง 'ประเภทสินค้า' → ประเภทงาน (ไม่ได้เลือก = None)"""
    value = value if isinstance(value, str) else ""
    for word, kind in (("ผสม", MIXED), ("สั่งผลิต", MTO), ("สต็อ", STOCK), ("เทรด", TRADE)):
        if word in value:
            return kind
    return None


def product_type(lot_type=None, warehouses=(), order_pur=None, is_project=False, so_type=None, item_statuses=()):
    """ประเภทงานของ SO 1 ใบ — ลำดับ: MTO > โครงการ > ประเภทที่เซลส์เลือกใน SO > รหัสคลังใน PO > Order Pur
    MTO = เซลส์/Lot ระบุสั่งผลิต หรือจัดซื้อตั้งสถานะรายการใน PO เป็น MT (ยกเว้นเซลส์เลือก "ผสม" ไว้แล้ว)
    (SO เก่าที่ยังไม่ได้เลือกประเภท จะดูจาก PO / Order Pur เหมือนเดิม)"""
    chosen = type_from_choice(so_type)
    made_to_order = chosen != MIXED and any(str(s).strip().upper() == "MT" for s in item_statuses or ())
    if chosen == MTO or type_from_choice(lot_type) == MTO or made_to_order:
        # lot แบบ "ผสม (…+สั่งผลิต)" ให้ผลเป็นผสม ไม่ใช่ MTO (type_from_choice ตรวจคำว่าผสมก่อน)
        return MTO
    if is_project:
        return PROJECT
    if chosen:
        return chosen
    parts = set()
    for w in warehouses or ():
        digits = re.sub(r"\D", "", str(w or ""))[-2:]
        if digits == "00":
            parts.add(TRADE)
        elif digits in ("02", "03", "04"):
            parts.add(STOCK)
    if len(parts) == 2:
        return MIXED
    if parts:
        return parts.pop()
    return type_from_order_pur(order_pur)


def type_from_order_pur(order_pur):
    """ประเภทงานจากช่อง Order Pur ที่เซลส์กรอก — ใช้เมื่อ SO ยังไม่มี PO (ยังไม่มีรหัสคลังให้ดู)
    ธรรมเนียมของเซลส์: ST / Stock = ของในสต็อก ; เลขอ้างอิงจัดซื้อ (เช่น 1117-06 K+P) หรือชื่อซัพ = สั่งซื้อ (Trade) ;
    เขียนทั้งสองอย่าง (เช่น 1006-05 K + Stock, ST+APC) = ผสม ; ทดสอบกับ SO ที่มี PO แล้ว 658 ใบ ตรงกัน 91%
    ช่องว่างเท่านั้นที่เป็น "ไม่ทราบ" (ช่องนี้เป็นช่องบังคับกรอกอยู่แล้ว)"""
    if not isinstance(order_pur, str) or not order_pur.strip():
        return UNKNOWN
    # WEB เป็นได้ทั้ง Trade และ Stock (ตามที่เซลส์แจ้ง) จึงไม่นับ — ถ้ามีแต่ WEB ให้รอดูจาก PO
    tokens = [t for t in re.split(r"[\s+/,&]+", order_pur.strip().lower()) if t and t != "web"]
    if not tokens:
        return UNKNOWN
    is_stock = lambda t: t == "stock" or re.fullmatch(r"st\d*", t) is not None
    has_stock = any(is_stock(t) for t in tokens)
    has_other = any(not is_stock(t) for t in tokens)
    if has_stock and has_other:
        return MIXED
    return STOCK if has_stock else TRADE


def purchase_label(po_numbers):
    """คอลัมน์ Purchase: Stock / PO n ใบ / ผสม (เลข PO ขึ้นต้น ST = ตัดจากสต็อก)"""
    pos = [str(p) for p in (po_numbers or []) if p]
    if not pos:
        return "-"
    n_stock = sum(1 for p in pos if p.upper().startswith("ST"))
    if n_stock == len(pos):
        return STOCK
    if n_stock == 0:
        return f"PO {len(pos)} ใบ"
    return f"{MIXED} (ST {n_stock} + PO {len(pos) - n_stock})"


def vat_of(pre_vat, required):
    """VAT 7% ของบิล — บิลเงินสด (ยอดต้องชำระ = ยอดก่อน VAT) เป็น 0"""
    if required > drs.TOL and abs(required - pre_vat) <= drs.TOL:
        return 0.0
    return round(pre_vat * (drs.VAT - 1), 2)


def th_short(d):
    return "-" if d is None or pd.isna(d) else f"{d.day:02d}/{d.month:02d}/{(d.year + 543) % 100:02d}"


def requested_terms(requested, time=None, flex_days=None, delivery=None):
    """เงื่อนไขวันส่งที่ลูกค้าต้องการ เช่น "ต้องตรงวัน · 07:00 น." — SO เก่าที่ไม่มีวันที่ต้องการ = ""
    ใส่วันที่ที่ลูกค้าต้องการนำหน้า เมื่อไม่ได้ส่ง delivery มา หรือวันส่งถูกแก้จนไม่ตรงกันแล้ว"""
    if requested is None or pd.isna(requested):
        return ""
    requested = pd.Timestamp(requested).date()
    parts = []
    if delivery is None or pd.isna(delivery) or pd.Timestamp(delivery).date() != requested:
        parts.append(th_short(requested))
    if flex_days is not None and not pd.isna(flex_days):
        parts.append("ต้องตรงวัน" if int(flex_days) == 0 else f"เลื่อนได้ {int(flex_days)} วัน")
    if isinstance(time, str) and time.strip():
        parts.append(f"{time.strip()} น.")
    return " · ".join(parts)


def _day(value):
    return None if value is None or pd.isna(value) else pd.Timestamp(value).date()


def delivery_initial(loaded):
    """ค่าตั้งต้นของช่องกำหนดวันส่งในหน้าแก้ SO: (วันที่ "YYYY-MM-DD" / None, เวลา, จำนวนวันที่เลื่อนได้)
    SO เก่าที่ไม่มีวันที่ลูกค้าต้องการ ใช้วันส่งเดิมในระบบ"""
    day = next((d for d in (_day(loaded.get(k)) for k in ("date_to_customer", "delivery_date", "requested_date")) if d), None)
    time = loaded.get("requested_time")
    flex = loaded.get("requested_flex_days")
    return (day.isoformat() if day else None, time.strip() if isinstance(time, str) else "",
            0 if flex is None or pd.isna(flex) else int(flex))


def delivery_changes(loaded, so_type, day, time, flex, bill_date=None):
    """สิ่งที่ต้องบันทึกเมื่อ Sales Manager แก้ประเภท SO / กำหนดวันส่ง → (dict คอลัมน์ที่เปลี่ยน, ข้อความผิดพลาด)
    ไม่ได้แตะช่องไหน = ไม่เขียนคอลัมน์นั้น (SO เก่าจึงไม่ถูกเติมค่าเองตอนแก้เรื่องอื่น)
    day = "YYYY-MM-DD" / None ; time = "HH:MM" / "" ; flex = int, None คือกรอกจำนวนวันไม่ถูกต้อง"""
    out = {}
    if so_type and so_type != loaded.get("so_product_type"):
        out["so_product_type"] = so_type
    old_day, old_time, old_flex = delivery_initial(loaded)
    time = (time or "").strip()
    if (day, time, flex) == (old_day, old_time, old_flex):
        return out, None
    if day is None:
        return {}, "กรุณาระบุวันที่ลูกค้าต้องการให้ครบ (วัน เดือน ปี)"
    if time and not re.fullmatch(r"([01]\d|2[0-3]):[0-5]\d", time):
        return {}, f"เวลา '{time}' ไม่ถูกต้อง (ตัวอย่าง 07:00, 13:30)"
    if flex is None:
        return {}, "เลือก 'เลื่อนได้' ต้องใส่จำนวนวัน 1–365"
    bill = _day(bill_date)
    if bill and day < bill.isoformat():
        return {}, "วันที่ลูกค้าต้องการต้องไม่ก่อนวันที่เปิด SO"
    out.update(requested_time=time or None, requested_flex_days=flex)
    if _day(loaded.get("requested_date")) is None:      # วันแรกที่ตกลงกับลูกค้า ลงครั้งเดียว ไม่เขียนทับ
        out["requested_date"] = day
    if day != old_day:                      # เปลี่ยนวันจริง → วันส่งในระบบตามไปด้วย (เหมือนหน้าสร้าง SO)
        out.update(delivery_date=day, date_to_customer=day)
    return out, None


def pay_label(required, paid, outstanding):
    if required <= drs.TOL or outstanding <= drs.TOL:
        return "ครบ"
    if paid <= 0.005:
        return "ยังไม่ชำระ"
    return f"มัดจำ {round(paid / required * 100)}%"


# ----------------------------------------------------------------------------- โหลดข้อมูล
def load_info(engine, so_numbers):
    """ข้อมูลเสริมต่อ SO: วันที่บิล วิธีส่ง ประเภทงาน เลข PO วันเปิด PO ใบแรก — index = เลข SO"""
    cols = ["bill_date", "delivery_type", "ptype", "po_numbers", "first_po", "is_project",
            "requested_date", "requested_time", "requested_flex_days"]
    if not so_numbers:
        return pd.DataFrame(columns=cols)
    sos = list({str(s) for s in so_numbers})
    base = pd.read_sql_query(
        "SELECT DISTINCT ON (c.so_number) c.so_number, c.bill_date::date AS bill_date, c.delivery_type, c.order_pur, c.so_product_type, "
        "c.requested_date, c.requested_time, c.requested_flex_days "
        "FROM commissions c WHERE c.is_active = 1 AND c.so_number = ANY(%(s)s) ORDER BY c.so_number, c.id DESC",
        engine, params={"s": sos})
    lots = pd.read_sql_query("SELECT so_number, product_type FROM project_lots WHERE so_number = ANY(%(s)s)",
                             engine, params={"s": sos})
    pos = pd.read_sql_query(
        f"SELECT so_number, po_number, timestamp::date AS d FROM purchase_orders "
        f"WHERE so_number = ANY(%(s)s) AND status NOT IN {_DEAD_PO} ORDER BY id", engine, params={"s": sos})
    wh = pd.read_sql_query(
        f"SELECT p.so_number, i.warehouse, i.status FROM purchase_order_items i JOIN purchase_orders p ON p.id = i.purchase_order_id "
        f"WHERE p.so_number = ANY(%(s)s) AND p.status NOT IN {_DEAD_PO} AND COALESCE(i.product_code, '') NOT LIKE 'EXP%%'",
        engine, params={"s": sos})
    lot_map = dict(zip(lots["so_number"], lots["product_type"]))
    po_map = pos.groupby("so_number")["po_number"].apply(list).to_dict() if len(pos) else {}
    first_po = pos.groupby("so_number")["d"].min().to_dict() if len(pos) else {}
    wh_map = wh.groupby("so_number")["warehouse"].apply(list).to_dict() if len(wh) else {}
    item_map = wh.groupby("so_number")["status"].apply(list).to_dict() if len(wh) else {}
    rows = []
    for r in base.itertuples():
        so = r.so_number
        rows.append((so, r.bill_date, r.delivery_type,
                     product_type(lot_map.get(so), wh_map.get(so), r.order_pur, so in lot_map, r.so_product_type, item_map.get(so)),
                     po_map.get(so, []), first_po.get(so), so in lot_map,
                     r.requested_date, r.requested_time, r.requested_flex_days))
    return pd.DataFrame(rows, columns=["so_number"] + cols).set_index("so_number")


def load_rows(engine, so_numbers, rep):
    """SO ตามเลขที่ระบุ ในรูปแบบเดียวกับ load_scope (ใช้ดูรายการตามช่วงวันที่ รวมใบที่ปิดงานแล้ว)"""
    sql = drs._SQL_SCOPE
    head = sql[:sql.index("WHERE c.is_active = 1")].replace("SELECT c.so_number", "SELECT DISTINCT ON (c.so_number) c.so_number", 1)
    raw = pd.read_sql_query(head + "WHERE c.is_active = 1 AND c.so_number = ANY(%(s)s) ORDER BY c.so_number, c.id DESC",
                            engine, params={"s": [str(s) for s in so_numbers]})
    return drs.add_risk(drs.enrich(raw, rep))


LEVEL_TH = {"urgent": "ด่วน", "watch": "เฝ้าระวัง", "normal": "ปกติ"}
# (หัวคอลัมน์, กว้าง, ชิดขวา)
TABLE_COLUMNS = [("วันที่", 85, False), ("SO", 140, False), ("ความเสี่ยง", 270, False), ("ลูกค้า", 230, False),
                 ("เซลส์", 105, False), ("ประเภทงาน", 95, False), ("Purchase", 150, False), ("จัดซื้อ (PU)", 105, False),
                 ("ค่าสินค้า", 120, True), ("ค่าบริการ", 100, True), ("ค่าขนส่ง", 100, True), ("ก่อน VAT", 120, True),
                 ("VAT 7%", 105, True), ("รวมสุทธิ", 120, True), ("ต่าง", 80, True), ("ชำระ", 100, False),
                 ("ค้างชำระ", 120, True), ("วันส่ง", 85, False), ("เงื่อนไขส่ง", 160, False), ("D-x", 60, False), ("การจัดส่ง", 220, False),
                 ("สถานะจัดซื้อ", 140, False)]
MONEY = ["ค่าสินค้า", "ค่าบริการ", "ค่าขนส่ง", "ก่อน VAT", "VAT 7%", "รวมสุทธิ", "ค้างชำระ"]


def build_table(df, info):
    """DataFrame ตามคอลัมน์ของตาราง (ตัวเลขยังเป็น float) + คอลัมน์ _level / _n สำหรับกรอง"""
    names = [c for c, _w, _r in TABLE_COLUMNS]
    out = []
    for r in df.itertuples():
        i = info.loc[r.so_number] if r.so_number in info.index else None
        pre = float(r.goods + r.service + r.ship)
        reason = " · ".join(t for _c, t in r.reasons)
        row = [th_short(i["bill_date"]) if i is not None else "-", r.so_number,
               LEVEL_TH[r.level] + (f": {reason}" if reason else ""), clean_text(r.customer_name) or "-", r.sale_key or "-",
               i["ptype"] if i is not None else UNKNOWN, purchase_label(i["po_numbers"]) if i is not None else "-",
               r.pu or UNASSIGNED, float(r.goods), float(r.service), float(r.ship), pre, vat_of(pre, r.required),
               float(r.required), "" if r.dq_diff is None or pd.isna(r.dq_diff) else f"{abs(r.dq_diff):,.0f}",
               pay_label(r.required, r.paid, r.outstanding), float(r.outstanding) + 0.0, th_short(r.delivery),
               (requested_terms(i.get("requested_date"), i.get("requested_time"), i.get("requested_flex_days"),
                                r.delivery) if i is not None else "") or "-",
               "-" if r.n == drs.NO_DELIVERY else _d_label(int(r.n)),
               (i["delivery_type"] if i is not None else None) or "-", STATUS_TH.get(r.status, r.status)]
        out.append(row + [r.level, int(r.n)])
    t = pd.DataFrame(out, columns=names + ["_level", "_n"])
    order = {"urgent": 0, "watch": 1, "normal": 2}
    return t.sort_values(["_level", "_n"], key=lambda s: s.map(order) if s.name == "_level" else s).reset_index(drop=True)


CHIPS = [("all", "ทั้งหมด"), ("urgent", "ด่วน"), ("watch", "เฝ้าระวัง"), ("today", "ส่งวันนี้"), ("overdue", "เกินกำหนด"),
         ("owe", "ค้างชำระ"), ("dq", "ยอดต่าง")]


def chip_mask(t, key):
    return {"all": pd.Series(True, index=t.index), "urgent": t["_level"] == "urgent", "watch": t["_level"] == "watch",
            "today": t["_n"] == 0, "overdue": t["ความเสี่ยง"].str.contains("เลยวันส่ง"), "owe": t["ค้างชำระ"] > drs.TOL,
            "dq": t["ต่าง"] != ""}[key]


def filter_table(t, chip="all", texts=None):
    """กรองด้วยชิปด่วน + ข้อความรายคอลัมน์ (บางส่วนของคำ ไม่สนตัวพิมพ์)"""
    if t.empty:
        return t
    mask = chip_mask(t, chip)
    for col, text in (texts or {}).items():
        text = text.strip().lower()
        if not text:
            continue
        if col in MONEY:                       # พิมพ์มีหรือไม่มีจุลภาคก็ได้
            text = text.replace(",", "")
            values = t[col].map(lambda v: f"{v:.2f}")
        else:
            values = t[col].astype(str).str.lower()
        mask &= values.str.contains(text, regex=False)
    return t[mask]


def _front(win, master, size):
    win.geometry(size)
    win.transient(master.winfo_toplevel())
    win.after(150, lambda: (win.lift(), win.focus_force()))


# ----------------------------------------------------------------------------- ตารางเต็ม
class SOTableWindow(CTkToplevel):
    def __init__(self, master, app_container, open_df, period_sos=None, period_text="", title=None):
        super().__init__(master)
        self.app_container = app_container
        self.engine = app_container.pg_engine
        self.open_df, self.period_sos = open_df, period_sos
        self.chip = "all"
        self.table = pd.DataFrame()
        self.shown = pd.DataFrame()
        self.title(title or "ตารางรายการ SO")
        _front(self, master, "1500x760")

        top = CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=10, pady=(10, 4))
        self.scope_names = ([title] if period_sos is None
                            else ["งานที่เปิดอยู่ ณ ตอนนี้", f"SO ตามช่วง: {period_text}"])
        self.scope_var = tk.StringVar(value=self.scope_names[0])
        for name in self.scope_names:
            ttk.Radiobutton(top, text=name, value=name, variable=self.scope_var, command=self.reload).pack(side="left", padx=(0, 14))
        CTkButton(top, text="Export Excel", width=110, command=self.export).pack(side="right")
        self.count_lbl = CTkLabel(top, text="", text_color="#6B7280")
        self.count_lbl.pack(side="right", padx=12)

        chips = CTkFrame(self, fg_color="transparent")
        chips.pack(fill="x", padx=10, pady=4)
        self.chip_btns = {}
        for key, label in CHIPS:
            b = CTkButton(chips, text=label, width=90, command=lambda k=key: self.set_chip(k))
            b.pack(side="left", padx=(0, 6))
            self.chip_btns[key] = (b, label)
        CTkLabel(chips, text="พิมพ์ในช่องเหนือคอลัมน์เพื่อกรอง · ดับเบิลคลิกแถวเพื่อดูรายละเอียด", text_color="#6B7280").pack(side="right")

        wrap = CTkFrame(self)
        wrap.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_rowconfigure(1, weight=1)
        scale = max(self.winfo_fpixels("1i") / 96.0, 1.0)
        columns = [(c, int(w * scale), right) for c, w, right in TABLE_COLUMNS]
        style = ttk.Style(self)
        style.configure("SO.Treeview", rowheight=int(26 * scale), font=("Segoe UI", 10))
        style.configure("SO.Treeview.Heading", font=("Segoe UI", 10, "bold"))

        # แถวกรองรายคอลัมน์ เลื่อนซ้าย–ขวาพร้อมตาราง
        total_width = sum(w for _c, w, _r in columns)
        self.filter_canvas = tk.Canvas(wrap, height=int(30 * scale), highlightthickness=0)
        self.filter_canvas.grid(row=0, column=0, sticky="ew")
        inner = tk.Frame(self.filter_canvas, width=total_width, height=int(30 * scale))
        self.filter_canvas.create_window(0, 0, window=inner, anchor="nw")
        self.filter_canvas.configure(scrollregion=(0, 0, total_width, int(30 * scale)))
        self.filters, x = {}, 0
        for name, width, _right in columns:
            e = ttk.Entry(inner)
            e.place(x=x + 1, y=3, width=width - 2, height=int(24 * scale))
            e.bind("<KeyRelease>", lambda _ev: self.refresh())
            self.filters[name] = e
            x += width

        names = [c for c, _w, _r in columns]
        self.tree = ttk.Treeview(wrap, columns=names, show="headings", style="SO.Treeview")
        for name, width, right in columns:
            self.tree.heading(name, text=name)
            self.tree.column(name, width=width, minwidth=width, stretch=False, anchor="e" if right else "w")
        self.tree.grid(row=1, column=0, sticky="nsew")
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        vsb.grid(row=1, column=1, sticky="ns")
        hsb = ttk.Scrollbar(wrap, orient="horizontal", command=self.tree.xview)
        hsb.grid(row=2, column=0, sticky="ew")

        def on_x(first, last):
            hsb.set(first, last)
            self.filter_canvas.xview_moveto(first)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=on_x)
        self.tree.bind("<Button-1>", lambda ev: "break" if self.tree.identify_region(ev.x, ev.y) == "separator" else None)
        self.tree.tag_configure("urgent", background="#FEF2F2")
        self.tree.tag_configure("watch", background="#FFFBEB")
        self.tree.tag_configure("total", background="#E0E7FF", font=("Segoe UI", 10, "bold"))
        self.tree.bind("<Double-1>", self.on_open)
        self.reload()

    def reload(self):
        try:
            if self.scope_var.get() == self.scope_names[0]:
                df = self.open_df
            else:
                df = load_rows(self.engine, self.period_sos, date.today())
            info = load_info(self.engine, list(df["so_number"]) if len(df) else [])
            self.table = build_table(df, info)
        except Exception as e:
            import traceback
            traceback.print_exc()
            messagebox.showerror("Error", f"โหลดตารางไม่สำเร็จ: {e}", parent=self)
            return
        self.refresh()

    def set_chip(self, key):
        self.chip = key
        self.refresh()

    def refresh(self):
        texts = {name: e.get() for name, e in self.filters.items()}
        for key, (button, label) in self.chip_btns.items():
            n = int(chip_mask(self.table, key).sum()) if len(self.table) else 0
            on = key == self.chip
            button.configure(text=f"{label} {n}", fg_color="#111827" if on else "white",
                             text_color="white" if on else "#374151", border_width=1, border_color="#D1D5DB",
                             hover_color="#374151" if on else "#F3F4F6")
        self.shown = filter_table(self.table, self.chip, texts)
        self.tree.delete(*self.tree.get_children())
        names = [c for c, _w, _r in TABLE_COLUMNS]
        for rec in self.shown.to_dict("records"):
            values = [f"{rec[c]:,.2f}" if c in MONEY else rec[c] for c in names]
            self.tree.insert("", "end", values=values, tags=(rec["_level"],))
        if len(self.shown):
            total = ["" for _ in names]
            total[names.index("SO")] = f"รวม {len(self.shown)} ใบ"
            for c in MONEY:
                total[names.index(c)] = f"{self.shown[c].sum():,.2f}"
            self.tree.insert("", "end", values=total, tags=("total",))
        self.count_lbl.configure(text=f"แสดง {len(self.shown)} จาก {len(self.table)} ใบ")

    def on_open(self, event):
        item = self.tree.identify_row(event.y)
        if not item or "total" in self.tree.item(item, "tags"):
            return
        so = self.tree.set(item, "SO")
        SODetailWindow(self, self.app_container, so)

    def export(self):
        if self.shown.empty:
            messagebox.showinfo("ไม่มีข้อมูล", "ไม่มีรายการให้ Export", parent=self)
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
                                            initialfile=f"ตารางSO_{date.today().strftime('%Y%m%d')}.xlsx", parent=self)
        if not path:
            return
        try:
            self.shown.drop(columns=["_level", "_n"]).to_excel(path, index=False)
            messagebox.showinfo("สำเร็จ", f"บันทึกไฟล์แล้ว:\n{path}", parent=self)
        except Exception as e:
            messagebox.showerror("Error", f"บันทึกไฟล์ไม่สำเร็จ: {e}", parent=self)


# ----------------------------------------------------------------------------- แผงรายละเอียด SO
STEPS = ["รับงาน", "เปิด PO", "อนุมัติ PO", "PO อนุมัติแล้ว"]


def step_index(status, has_pu, mp_pending):
    """จำนวนขั้นที่ผ่านแล้ว (0–4)"""
    if mp_pending:
        return 2
    if status in ("PO Sent", "HR Verified", "Paid"):
        return 4
    return 1 if (status == "PO In Progress" or has_pu) else 0


def checks_of(r, info):
    """รายการ "ตรวจก่อนดำเนินการ" ของ SO 1 ใบ: [(ผ่านไหม, ข้อความ)]"""
    pay = pay_label(r["required"], r["paid"], r["outstanding"])
    out = [(pay == "ครบ", f"การชำระเงิน: {pay} · ชำระแล้ว {r['paid']:,.2f} จาก {r['required']:,.2f}")]
    n = int(r["n"])
    if n == drs.NO_DELIVERY:
        out.append((False, "ยังไม่ระบุวันส่ง"))
    else:
        done = r["status"] in ("PO Sent", "HR Verified", "Paid")
        out.append((done or n > 1, f"วันส่ง {th_short(r['delivery'])} ({_d_label(n)})"))
    out += [(False, f"{code} {text}") for code, text in r["reasons"]]
    if info is not None and info["ptype"] == UNKNOWN:
        out.append((False, "ยังไม่ทราบประเภทงาน (ยังไม่มีรายการ PO)"))
    return out


NO_PO_ACCESS_ROLES = ("Sale", "Sale Support", "Sales Support", "")     # เซลส์ไม่เปิดดู PO (มีต้นทุน/ซัพ)
PO_STATUS_TH = {"Pending Approval": "รออนุมัติ", "Approved": "อนุมัติแล้ว", "Draft": "ร่าง"}


class SODetailWindow(CTkToplevel):
    def __init__(self, master, app_container, so_number, on_change=None):
        super().__init__(master)
        self.app_container = app_container
        self.so_number = so_number
        self.on_change = on_change              # เรียกหลังอนุมัติ/ตีกลับ/แก้ PO เพื่อให้หน้าที่เปิดมาโหลดข้อมูลใหม่
        self.title(f"รายละเอียด {so_number}")
        _front(self, master, "760x680")
        self.body = CTkScrollableFrame(self)
        self.body.pack(fill="both", expand=True, padx=10, pady=10)
        CTkButton(self, text="ปิด", width=100, command=self.destroy).pack(pady=(0, 10))
        self._build()

    def _changed(self):
        """PO ถูกอนุมัติ/ตีกลับ/แก้ไข → วาดหน้านี้ใหม่ และบอกหน้าที่เปิดมา"""
        if self.winfo_exists():
            self._build()
        if self.on_change:
            self.on_change()

    def _timeline(self, body, info, delivery, title, line):
        """ไทม์ไลน์วันส่ง A → B → C (อ่านอย่างเดียว) ; ไม่มีทั้งวันที่ลูกค้าต้องการและรายการ MT = ไม่แสดง"""
        try:
            items = po_delivery.load_so(self.app_container, self.so_number)
        except Exception as e:
            import traceback
            traceback.print_exc()
            line(f"โหลดวันของไม่สำเร็จ: {e}", "#B91C1C")
            return
        wanted = info["requested_date"] if info is not None else None
        has_wanted = wanted is not None and not pd.isna(wanted)
        if not has_wanted and not items:
            return
        title("ไทม์ไลน์วันส่ง")
        boxes = CTkFrame(body, fg_color="transparent")
        boxes.pack(fill="x", padx=8)
        boxes.grid_columnconfigure((0, 1, 2), weight=1, uniform="timeline")

        def box(column, head, value, note, filled):
            frame = CTkFrame(boxes, fg_color="#F0FDF4" if filled else "#F3F4F6", border_width=1,
                             border_color="#86EFAC" if filled else "#D1D5DB")
            frame.grid(row=0, column=column, padx=(0, 6), sticky="nsew")
            CTkLabel(frame, text=head, font=CTkFont(size=12), text_color="#4B5563").pack(anchor="w", padx=10, pady=(6, 0))
            CTkLabel(frame, text=value, font=CTkFont(size=16, weight="bold")).pack(anchor="w", padx=10)
            CTkLabel(frame, text=note, font=CTkFont(size=11), text_color="#6B7280", wraplength=190, justify="left",
                     anchor="w").pack(anchor="w", padx=10, pady=(0, 6))

        due, due_time, due_flex = delivery_tracking.current_terms({
            "requested_date": wanted, "date_to_customer": delivery, "delivery_date": None,
            "requested_time": info["requested_time"] if info is not None else None,
            "requested_flex_days": info["requested_flex_days"] if info is not None else None})
        if has_wanted and due == pd.Timestamp(wanted).date():
            terms = requested_terms(wanted, info["requested_time"], info["requested_flex_days"], wanted)
            box(0, "A · ลูกค้าต้องการ", th_short(due), terms or "-", True)
        elif has_wanted:
            note = f"เลื่อนแล้ว · วันแรก {th_short(pd.Timestamp(wanted))}" + (f" · {due_time} น." if due_time else "")
            box(0, "A · วันส่งล่าสุด", th_short(due), note, True)
        else:
            box(0, "A · ลูกค้าต้องการ", "—", "SO นี้ไม่ได้ระบุไว้", False)
        for column, (prefix, head) in enumerate((("ready", "B · ผลิตเสร็จ"), ("pickup", "C · รับของ")), start=1):
            latest, missing = po_delivery.latest_pickup(items, prefix)
            if not items:
                box(column, head, "—", "ไม่มีรายการสั่งผลิต (MT) ใน PO", False)
                continue
            value = th_short(pd.Timestamp(latest[0])) + (f" {latest[1]}" if latest[1] else "") if latest else "—"
            note = f"ยังไม่ลง {missing} จาก {len(items)} รายการ" if missing else f"ช้าที่สุดจาก {len(items)} รายการ"
            box(column, head, value, note, bool(latest) and not missing)

        if items:
            latest, missing = po_delivery.latest_pickup(items)
            result = po_delivery.lateness(due, due_time, due_flex, latest, missing)
            if result:
                color, mark = {"late": ("#B91C1C", "⚠ "), "tight": ("#B45309", "⚠ "),
                               "ok": ("#166534", "✓ "), "unknown": ("#6B7280", "• ")}[result[0]]
                line(mark + result[1], color)
        for item in items:
            v = po_delivery.clean(item)
            checked = item.get("checked_at")
            line(f"{item['po_number']} · {item.get('product_code') or '-'} {clean_text(item.get('product_name')) or ''} "
                 f"× {item['quantity']:,.2f}\n     B {po_delivery.th_date(v['ready_date'], v['ready_time'])}"
                 f"  ·  C {po_delivery.th_date(v['pickup_date'], v['pickup_time'])}"
                 f"  ·  {v['supplier_status'] or 'ยังไม่มีสถานะ'}"
                 + (f"  ·  เช็คล่าสุด {checked:%d/%m %H:%M}" if checked else ""))

    def _reschedule(self, r, info):
        has = info is not None
        due, time, _flex = delivery_tracking.current_terms({
            "requested_date": info["requested_date"] if has else None, "date_to_customer": r["delivery"],
            "delivery_date": None, "requested_time": info["requested_time"] if has else None,
            "requested_flex_days": info["requested_flex_days"] if has else None})
        try:
            latest, _missing = po_delivery.latest_pickup(po_delivery.load_so(self.app_container, self.so_number))
        except Exception as e:
            messagebox.showerror("Error", f"โหลดวันของไม่สำเร็จ: {e}", parent=self)
            return
        delivery_tracking.RescheduleWindow(
            self, self.app_container, {"so_number": self.so_number, "customer_name": r["customer_name"],
                                       "current": due, "time": time, "latest": latest}, on_saved=self._changed)

    def _open_po(self, po_id):
        from history_windows import PurchaseDetailWindow
        PurchaseDetailWindow(master=self, app_container=self.app_container, purchase_id=po_id,
                             on_save_callback=self._changed)

    def _build(self):
        so_number = self.so_number
        body = self.body
        for child in body.winfo_children():
            child.destroy()
        engine = self.app_container.pg_engine
        role = getattr(self.app_container, "current_user_role", "") or ""
        hide_cost = role == "Sale"                          # เซลส์ไม่เห็นผู้ขาย/ต้นทุน
        can_open_po = role not in NO_PO_ACCESS_ROLES
        try:
            df = load_rows(engine, [so_number], date.today())
            info_df = load_info(engine, [so_number])
            pos = pd.read_sql_query(
                f"SELECT id, po_number, supplier_name, status, total_cost, user_key FROM purchase_orders "
                f"WHERE so_number = %(s)s AND status NOT IN {_DEAD_PO} ORDER BY id", engine, params={"s": so_number})
        except Exception as e:
            import traceback
            traceback.print_exc()
            CTkLabel(body, text=f"โหลดข้อมูลไม่สำเร็จ: {e}", text_color="#B91C1C", wraplength=680).pack(pady=20)
            return
        if df.empty:
            CTkLabel(body, text=f"ไม่พบ SO {so_number}").pack(pady=20)
            return
        r = df.iloc[0]
        info = info_df.loc[so_number] if so_number in info_df.index else None
        ptype = info["ptype"] if info is not None else UNKNOWN

        def title(text):
            CTkLabel(body, text=text, font=CTkFont(size=14, weight="bold")).pack(anchor="w", pady=(10, 4))

        def line(text, color="#111827"):
            CTkLabel(body, text=text, text_color=color, anchor="w", justify="left", wraplength=690).pack(anchor="w", padx=8)

        head = CTkFrame(body, fg_color="transparent")
        head.pack(fill="x")
        CTkLabel(head, text=so_number, font=CTkFont(size=20, weight="bold")).pack(side="left")
        CTkLabel(head, text=f"  {ptype}  ", fg_color=TYPE_STYLE[ptype][0], text_color=TYPE_STYLE[ptype][1],
                 corner_radius=6).pack(side="left", padx=10)
        line(clean_text(r["customer_name"]) or "-")
        line(f"เซลส์ {r['sale_key'] or '-'} · จัดซื้อ {r['pu'] or UNASSIGNED} · {STATUS_TH.get(r['status'], r['status'])}")
        if info is not None:
            line(f"วันที่เปิด SO {th_short(info['bill_date'])} · การจัดส่ง {info['delivery_type'] or '-'}")

        title("ขั้นตอน")
        steps = CTkFrame(body, fg_color="transparent")
        steps.pack(fill="x", padx=8)
        done = step_index(r["status"], bool(r["pu"]), bool(r["mp_pending"]))
        for i, name in enumerate(STEPS):
            ok = i < done
            CTkLabel(steps, text=("✓ " if ok else f"{i + 1}. ") + name, corner_radius=6, width=150,
                     fg_color="#DCFCE7" if ok else "#E5E7EB", text_color="#166534" if ok else "#4B5563").pack(side="left", padx=(0, 6))

        self._timeline(body, info, r["delivery"], title, line)
        if delivery_tracking.can_reschedule(role, getattr(self.app_container, "current_user_key", None),
                                            r["sale_key"], r["status"]):
            CTkButton(body, text="📅 เลื่อนวันส่ง", width=150, fg_color="#D97706", hover_color="#B45309",
                      command=lambda: self._reschedule(r, info)).pack(anchor="w", padx=8, pady=(6, 0))

        title("ตรวจก่อนดำเนินการ")
        for ok, text in checks_of(r, info):
            line(("✓  " if ok else "⚠  ") + text, "#166534" if ok else "#B45309")

        title("ยอดขาย")
        pre = float(r["goods"] + r["service"] + r["ship"])
        line(f"ค่าสินค้า {r['goods']:,.2f} · ค่าบริการ {r['service']:,.2f} · ค่าขนส่ง {r['ship']:,.2f}")
        line(f"ก่อน VAT {pre:,.2f} · VAT {vat_of(pre, r['required']):,.2f} · รวมสุทธิ {r['required']:,.2f}")

        title(f"ใบสั่งซื้อ ({len(pos)})")
        if pos.empty:
            line("ยังไม่มี PO", "#6B7280")
        elif can_open_po:
            waiting = int((pos["status"] == "Pending Approval").sum())
            line("กดที่เลข PO / ST / MT เพื่อเปิดดูรายละเอียด" + (" อนุมัติ หรือตีกลับ" if waiting else ""), "#C2410C")
        for p in pos.itertuples():
            text = f"{p.po_number} · {PO_STATUS_TH.get(p.status, p.status)}"
            if not hide_cost:
                text += f" · {clean_text(p.supplier_name) or '-'} · ต้นทุน {float(p.total_cost or 0):,.2f} · {p.user_key or '-'}"
            if can_open_po:
                CTkButton(body, text=text, anchor="w", fg_color="#FFF7ED" if p.status == "Pending Approval" else "transparent",
                          text_color="#1D4ED8", hover_color="#DBEAFE", border_width=1 if p.status == "Pending Approval" else 0,
                          border_color="#FDBA74", height=30, font=CTkFont(size=12, underline=True),
                          command=lambda pid=int(p.id): self._open_po(pid)).pack(fill="x", padx=8, pady=1)
            else:
                line(text)
