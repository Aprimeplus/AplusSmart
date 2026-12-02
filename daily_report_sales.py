# daily_report_sales.py
# Daily Report ใหม่ — มุมมอง "ฝ่ายขาย" (เฟส 2 ต่อจาก daily_report_purchasing.py) ตามต้นแบบของ PM
#   1) Scoreboard เซลส์ · วันนี้ & รอบเดือน   2) ติดตามเงิน (ค้างชำระ)   3) รายการ SO พร้อมระดับความเสี่ยง
# วาดด้วย Canvas (canvas_board.py) เพื่อให้โหลดเร็ว (วิดเจ็ตต่อเซลล์ช้าเป็นนาทีบนเครื่องจริง)
#
# กติกาที่เป็น "ร่าง" ให้ PM ตรวจ/แก้ อยู่ในค่าคงที่ด้านล่าง (ต้นแบบอ้างเอกสาร DEV-SPEC-RISK-6911-001 ซึ่งไม่มีให้ — เดาจากภาพ):
#   - ขอบเขต SO ในรายการ = เหมือนกระดานจัดซื้อ (Pending PU / PO In Progress / PO Sent ที่ยังไม่ผ่านวันส่ง, ซ่อนงานเปิดที่เลยกำหนดเกิน STALE_DAYS)
#   - ยอดจอง (วันนี้ / MTD) = SO ที่ลงวันที่บิล (bill_date) ในช่วงวันที่ และผ่านการอนุมัติแล้ว ไม่รวมสถานะใน EXCLUDE_STATUSES
#     (ยกเลิก / ถูกตีกลับ / รอ Sale Manager อนุมัติ / ร่าง) — ไม่ใช่ยอดวัดเป้า KPI ซึ่งหน้า Sale Revenue Report วัดจากใบจ่ายค่าคอม
#   - รอบเดือน: เริ่มวันที่ CYCLE_START_DAY ของเดือน (26 = รอบ 26–25 ; ปีหน้าเดือนต่อเดือนให้ตั้งเป็น 1)
#   - ยอดต่าง: ยอดที่ต้องชำระ เทียบกับ (สินค้า+บริการ+ขนส่ง) × 1.07 หรือ ×1.00 (กรณีไม่คิด VAT) คลาดเกิน 1 บาทถึงติดป้าย
#     (ต้นแบบคำนวณขาดค่าขนส่ง ทำให้ SO ที่มีค่าขนส่งติดป้าย "ต่าง" ผิดทุกใบ — ที่นี่รวมค่าขนส่งแล้ว)
import tkinter as tk
from tkinter import messagebox, filedialog
from datetime import date, datetime, timedelta
import traceback

import pandas as pd
from customtkinter import (CTkFrame, CTkLabel, CTkButton, CTkFont, CTkOptionMenu)

import commission_cycle as cc
import pu_wait
from post_verify_alerts import NON_COMMISSION_SALE_KEYS
import report_filter as rf
from canvas_board import BoardCanvas, clean_text
from daily_report_purchasing import _d_label, _severity, SEV, STALE_DAYS, UNASSIGNED

CYCLE_START_DAY = 26          # วันเริ่มรอบเดือนของยอดสะสม (MTD)
AUTO_REFRESH_MS = 5 * 60 * 1000
VAT = 1.07
TOL = 1.0                      # ผลต่างที่ยอมรับได้ (บาท)
MONEY_CARDS = 4                # จำนวนการ์ด "ติดตามเงิน"
EXCLUDE_STATUSES = ("Cancelled", "Cancelled by PU", "Rejected by SM", "Pending Sale Manager Approval", "Draft", "Original")
_EXCL_SQL = ", ".join("'" + x + "'" for x in EXCLUDE_STATUSES)

# ระดับความเสี่ยงของแต่ละเหตุ: ลำดับในลิสต์ = ลำดับความสำคัญที่ใช้โชว์เป็นเหตุหลัก
RISK_ORDER = ["DL-03", "DL-04", "PY-01", "DQ-01", "DL-05"]
RISK_LEVEL = {"DL-03": "urgent", "DL-04": "urgent", "PY-01": "watch", "DQ-01": "watch", "DL-05": "watch"}

LEVEL_STYLE = {   # (ข้อความ, พื้นป้าย, ตัวอักษร, แถบซ้าย)
    "urgent": ("ด่วน", "#FEE2E2", "#B91C1C", "#C2410C"),
    "watch":  ("เฝ้าระวัง", "#FFEDD5", "#C2410C", "#EA7B1E"),
    "normal": ("ปกติ", "#E5E7EB", "#4B5563", "#CBD5E1"),
}

_SQL_SCOPE = """
SELECT c.so_number, c.customer_name, c.status, c.sale_key,
       COALESCE(c.date_to_customer, c.delivery_date) AS delivery,
       COALESCE(NULLIF(c.user_key, ''),
                (SELECT po.user_key FROM purchase_orders po
                  WHERE po.so_number = c.so_number
                    AND po.status NOT IN ('Cancelled', 'Cancelled by PU', 'Rejected', 'Rejected by SM')
                  ORDER BY po.id LIMIT 1)) AS pu,
       COALESCE(c.sales_service_amount, 0)                                       AS goods,
       COALESCE(c.cutting_drilling_fee, 0) + COALESCE(c.other_service_fee, 0)    AS service,
       COALESCE(c.shipping_cost, 0) + COALESCE(c.relocation_cost, 0)             AS ship,
       COALESCE(c.total_payment_amount, 0)                                       AS paid,
       COALESCE(c.difference_amount, 0)                                          AS diff,
       EXISTS (SELECT 1 FROM purchase_orders pp
                WHERE pp.so_number = c.so_number AND pp.status = 'Pending Approval') AS mp_pending
FROM commissions c
WHERE c.is_active = 1
  AND c.status IN ('Pending PU', 'PO In Progress', 'PO Sent')
  AND COALESCE(c.date_to_customer, c.delivery_date) IS NOT NULL
ORDER BY COALESCE(c.date_to_customer, c.delivery_date), c.so_number
"""

# SO ที่บันทึกในช่วงวันที่ (ไม่รวมยกเลิก/ถูกตีกลับ) — ใช้ทั้ง "วันนี้" และ MTD
_SQL_SOLD_TEMPLATE = """
SELECT DISTINCT ON (c.so_number) c.so_number, c.sale_key, COALESCE(c.sales_service_amount, 0) AS goods,
       __DATE__ AS rec_date, c.customer_name, c.status, COALESCE(c.difference_amount, 0) AS diff,
       COALESCE(c.cutting_drilling_fee, 0) + COALESCE(c.other_service_fee, 0) AS service,
       COALESCE(c.shipping_cost, 0) + COALESCE(c.relocation_cost, 0) AS ship,
       COALESCE(c.total_payment_amount, 0) AS paid, c.payout_id
FROM commissions c
WHERE c.is_active = 1
  AND c.status NOT IN (__EXCL__)
  AND __DATE__ BETWEEN %(d1)s AND %(d2)s
ORDER BY c.so_number, c.id DESC
""".replace("__EXCL__", _EXCL_SQL)

# "กรองวันที่ตาม" ของหน้าฝ่ายขาย — ยอดสะสมรอบคอมใช้วันที่บิลเสมอ
DATE_BASIS = {"วันเปิด SO": "c.bill_date::date",
              "วันส่ง": "COALESCE(c.date_to_customer, c.delivery_date)",
              "วันรับชำระ": "COALESCE(c.payment1_date, c.payment_date)"}
_SQL_SOLD = _SQL_SOLD_TEMPLATE.replace("__DATE__", DATE_BASIS["วันเปิด SO"])


def sold_between(engine, d1, d2, basis="วันเปิด SO"):
    sold = pd.read_sql_query(_SQL_SOLD_TEMPLATE.replace("__DATE__", DATE_BASIS[basis]), engine,
                             params={"d1": d1, "d2": d2})
    sold["goods"] = pd.to_numeric(sold["goods"], errors="coerce").fillna(0.0)
    sold["rec_date"] = pd.to_datetime(sold["rec_date"]).dt.date
    return sold

ROUND_WHERE = "c.commission_month = %(m)s AND c.commission_year = %(y)s"


def sold_in_cycle(engine, cycle, start, end):
    """SO ของรอบคอม = ใบที่ระบุรอบค่าคอมเดือนนั้นในใบ SO (ไม่ว่าบิลวันไหน) ; ช่วงพิเศษ/ไม่มีรอบ นับตามวันที่บิล start–end"""
    rnd = cc.round_of(cycle)
    if rnd is None:
        return sold_between(engine, start, end)
    sql = _SQL_SOLD_TEMPLATE.replace("__DATE__ BETWEEN %(d1)s AND %(d2)s", ROUND_WHERE).replace(
        "__DATE__", DATE_BASIS["วันเปิด SO"])
    sold = pd.read_sql_query(sql, engine, params={"m": rnd[0], "y": rnd[1]})
    sold["goods"] = pd.to_numeric(sold["goods"], errors="coerce").fillna(0.0)
    sold["rec_date"] = pd.to_datetime(sold["rec_date"]).dt.date
    return sold


_SQL_TARGETS = "SELECT sale_key, sale_name, COALESCE(sales_target, 0) AS target FROM sales_users WHERE role = 'Sale' AND status = 'Active'"


def _cycle_start(rep):
    if CYCLE_START_DAY <= 1:
        return rep.replace(day=1)
    if rep.day >= CYCLE_START_DAY:
        return rep.replace(day=CYCLE_START_DAY)
    prev = rep.replace(day=1) - timedelta(days=1)
    return prev.replace(day=min(CYCLE_START_DAY, 28))


def cycle_start(engine, rep):
    """วันเริ่มรอบที่ครอบวันที่รายงาน จากตาราง commission_cycle ; ไม่มีตาราง/ไม่มีรอบ = วิธีเดิม"""
    cyc = cc.find_cycle(cc.load_cycles(engine), rep)
    return cyc["start_date"] if cyc else _cycle_start(rep)


def _fmt(x, dec=2):
    return f"{x:,.{dec}f}"


# เซลส์ที่นับรวมกันเป็นแถวเดียว (ตรงกับ PERSON_MERGE ของกราฟเป้าการขาย ใน sales_target_widget.py)
SALE_GROUPS = {"VOW-S": "VOW (S+P)", "VOW-P": "VOW (S+P)"}


def sale_group(sale_key):
    return SALE_GROUPS.get(sale_key, sale_key)


def total_row(rows):
    """แถวรวมของ Scoreboard — เฉลี่ย/บิล คิดจากยอดรวม ÷ จำนวนบิลรวม (ไม่ใช่เฉลี่ยของค่าเฉลี่ย)"""
    total = {k: sum(r[k] for r in rows) for k in ("cnt", "amt", "mtd", "outstanding", "pending_po")}
    total["avg"] = total["amt"] / total["cnt"] if total["cnt"] else 0.0
    return total


def risk_reasons(r):
    """คืนลิสต์ (code, ข้อความ) ของ SO หนึ่งแถว เรียงตาม RISK_ORDER"""
    out = {}
    n, st = int(r["n"]), r["status"]
    is_open = st in ("Pending PU", "PO In Progress")
    if is_open and n < 0:
        out["DL-03"] = f"เลยวันส่ง {-n} วัน"
    if is_open and n in (0, 1):
        out["DL-04"] = "ส่งวันนี้ ยังไม่มี PO" if n == 0 else "ส่งพรุ่งนี้ ยังไม่มี PO"
    if r["required"] > TOL and r["paid"] <= 0.005 and st in ("PO In Progress", "PO Sent"):
        out["PY-01"] = "ยังไม่ชำระ แต่จัดซื้อดำเนินการแล้ว"
    if r["dq_diff"] is not None and not pd.isna(r["dq_diff"]):
        out["DQ-01"] = f"ยอดต่าง {abs(r['dq_diff']):,.0f} บาท · ตรวจ: {r['sale_key'] or '-'}"
    if st == "Pending PU" and not r["pu"]:
        out["DL-05"] = "ไม่มีผู้รับงาน"
    return [(c, out[c]) for c in RISK_ORDER if c in out]


NO_DELIVERY = 9999            # D-x ของ SO ที่ไม่มีวันส่ง (ไม่เข้าเงื่อนไขเสี่ยงส่งไม่ทัน)


def enrich(raw, rep):
    """เติมคอลัมน์คำนวณ (D-x, ยอดที่ต้องชำระ, ค้างชำระ, ยอดต่างจากสูตร) ให้ผลจาก SQL รูปแบบ _SQL_SCOPE"""
    raw["delivery"] = pd.to_datetime(raw["delivery"]).dt.date
    raw["n"] = raw["delivery"].apply(lambda d: NO_DELIVERY if pd.isna(d) else (d - rep).days)
    raw["pu"] = raw["pu"].apply(lambda v: v if isinstance(v, str) and v.strip() else None)
    for c in ("goods", "service", "ship", "paid", "diff"):
        raw[c] = pd.to_numeric(raw[c], errors="coerce").fillna(0.0)
    raw["required"] = raw["paid"] - raw["diff"]                      # ยอดที่ต้องชำระตามระบบ
    raw["outstanding"] = (-raw["diff"]).clip(lower=0)

    base = raw["goods"] + raw["service"] + raw["ship"]
    exp_vat, exp_cash = base * VAT, base
    ok = ((raw["required"] - exp_vat).abs() <= TOL) | ((raw["required"] - exp_cash).abs() <= TOL) | (raw["required"] <= TOL)
    raw["dq_diff"] = (raw["required"] - exp_vat).where(~ok, None)           # เก็บส่วนต่างเฉพาะแถวที่ไม่ตรงสูตร
    raw["dq_diff"] = raw["dq_diff"].apply(lambda v: None if pd.isna(v) else float(v))
    return raw


def add_risk(df):
    """เติมเหตุความเสี่ยงและระดับ"""
    # ตารางว่าง (เช่น เลือกวันที่ล่วงหน้า) → apply จะคืน DataFrame แล้ว error
    df["reasons"] = df.apply(risk_reasons, axis=1) if not df.empty else pd.Series(dtype=object)
    df["level"] = df["reasons"].apply(
        lambda rs: "urgent" if any(RISK_LEVEL[c] == "urgent" for c, _ in rs) else ("watch" if rs else "normal"))
    return df


def load_scope(engine, rep):
    """โหลดขอบเขต SO ของรายงาน (งานเปิด + PO Sent ที่ยังไม่ผ่านวันส่ง) พร้อมคำนวณ D-x, ยอดต่าง, เหตุความเสี่ยง, ระดับ
    ใช้ร่วมกันทั้งกระดานฝ่ายขายและภาพรวมผู้บริหาร เพื่อให้ตัวเลขตรงกันทุกหน้า — คืน (DataFrame, จำนวนงานเปิดค้างเก่าที่ซ่อน)"""
    raw = enrich(pd.read_sql_query(_SQL_SCOPE, engine), rep)

    is_open = raw["status"].isin(["Pending PU", "PO In Progress"])
    stale = is_open & (raw["n"] < -STALE_DAYS)
    keep = (~stale) & (is_open | (raw["n"] >= 0))
    df = add_risk(raw[keep].reset_index(drop=True))
    return df, int(stale.sum())


class SalesDailyBoard(CTkFrame):
    def __init__(self, master, app_container, sale_key_filter=None, **kwargs):
        super().__init__(master, fg_color="#F3F4F6", **kwargs)
        self.app_container = app_container
        self._acc_start = _cycle_start(date.today())          # load_data อ่านจากตารางรอบคอมทับ
        self.pg_engine = app_container.pg_engine
        self.locked_sale = sale_key_filter          # Sale ดูได้เฉพาะของตัวเอง
        self.df = pd.DataFrame()
        self.today_df = pd.DataFrame()
        self.mtd_df = pd.DataFrame()
        self.targets = pd.DataFrame()
        self._stale_hidden = 0
        self.ref = date.today()                     # วันอ้างอิงของยอดสะสมรอบคอม
        self.period_text = "วันนี้"
        self.acc_name = "สะสมรอบคอม"
        self.cycle = None
        self.cycles, self.holidays = [], []
        self.wait_df = pd.DataFrame()                # งานรอจัดซื้อรับงาน + อายุเทียบ SLA (ไม่ตัดงานค้างเก่า)
        self.rules = dict(pu_wait.DEFAULT_SLA)
        self.chip = "all"
        self.sale_pick = None                      # เซลส์ที่คลิกจาก Scoreboard เพื่อกรองรายการ

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # ---------- header ----------
        head = CTkFrame(self, fg_color="white", corner_radius=10)
        head.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 6))
        CTkLabel(head, text="รายงานฝ่ายขาย", font=CTkFont(size=18, weight="bold"), text_color="#111827").pack(
            side="left", padx=(16, 8), pady=10)
        CTkLabel(head, text="Daily Report · ยอดขาย & ติดตามงาน", font=CTkFont(size=12), text_color="#6B7280").pack(side="left")
        CTkButton(head, text="Export Excel", width=110, fg_color="white", text_color="#111827", border_width=1,
                  border_color="#D1D5DB", hover_color="#F3F4F6", command=self.export_excel).pack(side="right", padx=(6, 14))
        CTkButton(head, text="🔄 ดึงข้อมูล", width=110, fg_color="#1D4ED8", hover_color="#1E40AF",
                  command=self.load_data).pack(side="right", padx=6)
        CTkButton(head, text="⚙ SLA รอรับงาน", width=120, fg_color="white", text_color="#111827", border_width=1,
                  border_color="#D1D5DB", hover_color="#F3F4F6",
                  command=lambda: pu_wait.open_settings(self, self.app_container, on_saved=self.load_data)).pack(side="right", padx=6)
        CTkButton(head, text="ตาราง SO แบบเต็ม", width=130,fg_color="white", text_color="#111827", border_width=1,
                  border_color="#D1D5DB", hover_color="#F3F4F6", command=self.open_table).pack(side="right", padx=6)
        self.sale_var = tk.StringVar(value=self.locked_sale or "ทั้งหมด")
        self.sale_menu = CTkOptionMenu(head, variable=self.sale_var, values=[self.locked_sale or "ทั้งหมด"], width=150,
                                       command=self._on_sale_menu)
        self.sale_menu.pack(side="right", padx=6)
        if self.locked_sale:
            self.sale_menu.configure(state="disabled")
        CTkLabel(head, text="เซลส์:", text_color="#6B7280").pack(side="right")
        bar = CTkFrame(self, fg_color="white", corner_radius=10)
        bar.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 6))
        self.basis_var = tk.StringVar(value="วันเปิด SO")
        basis = CTkFrame(bar, fg_color="transparent")
        basis.pack(side="right", anchor="n", padx=12, pady=8)
        CTkLabel(basis, text="กรองวันที่ตาม", text_color="#6B7280").pack(side="left", padx=(0, 6))
        CTkOptionMenu(basis, variable=self.basis_var, values=list(DATE_BASIS), width=130,
                      command=lambda _v: self.load_data()).pack(side="left")
        self.filter = rf.FilterBar(bar, self.pg_engine, on_change=self.load_data)
        self.filter.pack(side="left", fill="x", expand=True, padx=12, pady=8)

        self.board = BoardCanvas(self, bg="#F3F4F6", on_resize=self.render)
        self.board.grid(row=2, column=0, sticky="nsew", padx=6, pady=(0, 4))

        self.note_lbl = CTkLabel(self, text="", font=CTkFont(size=11), text_color="#6B7280", anchor="w")
        self.note_lbl.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 8))

        self.after(150, self.load_data)
        self._schedule_refresh()

    # ------------------------------------------------------------------ data
    def _report_date(self):
        return self.ref

    def load_data(self, silent=False):
        try:
            today = date.today()
            d1, d2 = self.filter.get_range()
            rep = min(d2, today) if d1 <= today else d2
            self.ref = rep
            self.period_text = rf.period_label(d1, d2)
            self.df, self._stale_hidden = load_scope(self.pg_engine, today)      # "ณ ตอนนี้" ไม่ขึ้นกับตัวกรอง

            self.cycles = self.filter.cycles = cc.load_cycles(self.pg_engine)
            hol = pd.read_sql_query("SELECT holiday_date FROM company_holidays", self.pg_engine)
            self.holidays = [pd.Timestamp(x).date() for x in hol["holiday_date"]]
            picked = self.filter.selected_cycle()                    # โหมด "รอบคอม" = นับตามรอบในใบ SO
            # โหมดช่วงวันที่: แถวรอบคอมยึดรอบที่ช่วงครอบวันมากที่สุด
            cycle = picked or cc.dominant_cycle(self.cycles, min(d1, rep), rep)
            self.cycle = cycle
            self._acc_start = cycle["start_date"] if cycle else _cycle_start(rep)
            self.acc_name = f"รอบคอม {cycle['name_th']}" if cycle else "สะสมรอบคอม"
            self.mtd_df = sold_in_cycle(self.pg_engine, cycle, self._acc_start,
                                        min(rep, cycle["end_date"]) if cycle else rep)
            if picked:
                self.period_text = "รอบคอม"
                self.today_df = self.mtd_df
            else:
                self.today_df = sold_between(self.pg_engine, d1, d2, self.basis_var.get())   # ยอด "ตามช่วง"
            self.targets = pd.read_sql_query(_SQL_TARGETS, self.pg_engine)
            self.rules = pu_wait.load_rules(self.pg_engine)
            self.wait_df = pu_wait.load_wait(self.pg_engine, today, self.holidays, self.rules)

            sales = sorted({s for s in self.df["sale_key"].dropna()} | set(self.today_df["sale_key"].dropna()))
            if not self.locked_sale:
                cur = self.sale_var.get()
                self.sale_menu.configure(values=["ทั้งหมด"] + sales)
                if cur not in (["ทั้งหมด"] + sales):
                    self.sale_var.set("ทั้งหมด")
            self.render()
        except Exception as e:
            traceback.print_exc()
            if not silent:            # รีเฟรชอัตโนมัติไม่เด้งหน้าต่างซ้ำๆ ถ้าฐานข้อมูลสะดุด (คงข้อมูลเดิมไว้)
                messagebox.showerror("Error", f"ดึงข้อมูลรายงานฝ่ายขายไม่สำเร็จ: {e}", parent=self)

    def open_table(self):
        import so_overview
        s = self._active_sale()
        period = self.today_df if s is None else self.today_df[self.today_df["sale_key"] == s]
        so_overview.SOTableWindow(self, self.app_container, open_df=self._scope_df(),
                                  period_sos=list(period["so_number"]) if len(period) else [],
                                  period_text=f"{self.period_text} (กรองตาม{self.basis_var.get()})")

    def _open_detail(self, so_number):
        import so_overview
        so_overview.SODetailWindow(self, self.app_container, so_number, on_change=self.load_data)

    def _on_sale_menu(self, _v):
        self.sale_pick = None
        self.render()

    def _active_sale(self):
        if self.locked_sale:
            return self.locked_sale
        v = self.sale_var.get()
        return None if v == "ทั้งหมด" else v

    def _scope_df(self):
        s = self._active_sale()
        return self.df if (s is None or self.df.empty) else self.df[self.df["sale_key"] == s]

    def _range_info(self):
        d1, d2 = self.filter.get_range()
        s = self._active_sale()
        t = self.targets
        if s is None:
            return rf.range_info(self.cycles, d1, d2, self.holidays, t["target"].sum() if len(t) else 0)
        personal = float(t.loc[t["sale_key"] == s, "target"].sum()) if len(t) else 0.0
        own = [dict(c, company_target=None) for c in self.cycles]
        info = rf.range_info(own, d1, d2, self.holidays, personal)
        info["source"] = info["source"].replace("ผลรวมเป้ารายคน", f"เป้าส่วนตัว {s}")
        return info

    def _score_sheet(self):
        s = self._active_sale()
        pick = lambda x: x if (s is None or x.empty) else x[x["sale_key"] == s]
        period, acc = pick(self.today_df), pick(self.mtd_df)
        if s is None:
            period = period.assign(sale_key=period["sale_key"].map(sale_group))
            acc = acc.assign(sale_key=acc["sale_key"].map(sale_group))
        t = pd.DataFrame({f"SO {self.period_text}": period.groupby("sale_key")["so_number"].count(),
                          f"ยอด{self.period_text}": period.groupby("sale_key")["goods"].sum(),
                          "ยอดสะสมรอบคอม": acc.groupby("sale_key")["goods"].sum()}).fillna(0)
        t = t.sort_values(f"ยอด{self.period_text}", ascending=False)
        t.loc["รวม"] = t.sum()
        return t.rename_axis("เซลส์").reset_index()

    def _summary(self):
        s = self._active_sale()
        pick = lambda x: x if (s is None or x.empty) else x[x["sale_key"] == s]
        table = rf.summary_table(pick(self.mtd_df), pick(self.today_df), self.acc_name, self.period_text)
        return table.iloc[:1] if self.filter.selected_cycle() else table      # โหมดรอบคอมสองแถวเหมือนกัน แสดงแถวเดียว

    # ---------------------------------------------------------------- render
    def render(self):
        bc = self.board
        S = bc.S
        bc.clear()
        W = bc.width
        M = S(10)
        y = M
        if self.cycles or len(self.targets):
            self.filter.set_info(self._range_info())
        y = self._draw_summary(M, y, W - 2 * M) + S(10)
        y = self._draw_scoreboard(M, y, W - 2 * M) + S(10)
        y = self._draw_wait(M, y, W - 2 * M) + S(10)
        y = self._draw_money(M, y, W - 2 * M) + S(10)
        y = self._draw_list(M, y, W - 2 * M)
        bc.set_height(y + M)
        rep = self._report_date()
        txt = f"รายงาน ณ {rep.day:02d}/{rep.month:02d}/{rep.year + 543} · {self.acc_name}"
        if self._stale_hidden:
            txt += f"  |  ไม่แสดงงานเปิดที่เลยกำหนดเกิน {STALE_DAYS} วัน {self._stale_hidden} รายการ"
        self.note_lbl.configure(text=txt)

    def _card_bg(self, x, y, w):
        bc = self.board
        return bc.rrect(x, y, x + w, y + 10, r=bc.S(12), fill="white", outline="#E5E7EB")

    def _card_header(self, x, y, w, title, hint=""):
        bc = self.board
        S = bc.S
        bc.text(x + S(16), y + S(12), title, size=13, bold=True)
        if hint:
            bc.text(x + w - S(16), y + S(16), hint, size=9, fill="#6B7280", anchor="ne")
        return y + S(46)

    # ---------- 0) สรุปยอดแบบ Excel ----------
    def _draw_summary(self, x, y, w):
        bc = self.board
        S = bc.S
        bg = self._card_bg(x, y, w)
        basis = ("นับตามรอบค่าคอมที่ระบุในใบ SO" if self.filter.selected_cycle()
                 else f"ช่วงที่เลือกกรองตาม{self.basis_var.get()} · แถวรอบคอมนับตามรอบในใบ SO")
        cy = self._card_header(x, y, w, "สรุปยอด", basis)
        if self.mtd_df.columns.empty:
            bc.set_rrect(bg, x, y, x + w, cy + S(30), r=S(12))
            return cy + S(30)
        table = self._summary()
        inner_x, inner_w = x + S(16), w - S(32)
        first = inner_w * 0.17
        cw = (inner_w - first) / len(rf.SUMMARY_COLUMNS)
        hy = cy
        for i, head in enumerate(rf.SUMMARY_COLUMNS):
            _, bb = bc.text(inner_x + first + cw * (i + 1) - S(6), cy, head.replace(" (", "\n("), size=9,
                            fill="#6B7280", anchor="ne")
            hy = max(hy, bb[3])
        cy = hy + S(8)
        bc.line(inner_x, cy - S(4), inner_x + inner_w, cy - S(4))
        for row in table.itertuples(index=False):
            _, label_bb = bc.text(inner_x, cy + S(4), row[0], size=10, bold=True, width=first - S(6))
            for i, val in enumerate(row[1:]):
                text = f"{int(val)}" if rf.SUMMARY_COLUMNS[i] == "จำนวนบิล" else _fmt(val)
                bc.text(inner_x + first + cw * (i + 1) - S(6), cy + S(4), text, size=11, anchor="ne")
            cy = max(cy + S(34), label_bb[3] + S(10))       # จอแคบชื่อแถวขึ้น 2 บรรทัด
            bc.line(inner_x, cy - S(4), inner_x + inner_w, cy - S(4), fill="#F3F4F6")
        s = self._active_sale()
        acc = self.mtd_df if (s is None or self.mtd_df.empty) else self.mtd_df[self.mtd_df["sale_key"] == s]
        st = rf.round_status(acc)
        bc.text(inner_x, cy + S(2), f"{self.acc_name}: {rf.status_text(st)}", size=10, bold=True,
                fill="#166534" if st["final"] else "#B45309")
        cy += S(22)
        bc.text(inner_x, cy + S(2), "รวมทั้งบิล = (ค่าสินค้า + ค่าส่ง/ตัด/เจาะ) × 1.07 · ชำระแล้ว/ค้างชำระ คือสถานะปัจจุบันของบิลในแถวนั้น",
                size=9, fill="#6B7280")
        bottom = cy + S(28)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---------- 1) scoreboard ----------
    def _draw_scoreboard(self, x, y, w):
        bc = self.board
        S = bc.S
        bg = self._card_bg(x, y, w)
        cy = self._card_header(x, y, w, f"Scoreboard เซลส์ · {self.acc_name if self.filter.selected_cycle() else self.period_text + ' & รอบคอม'}", f"เรียงตามยอด{self.period_text} · คลิกชื่อเพื่อกรองรายการ SO ด้านล่าง")
        sales = (set(self.today_df["sale_key"].dropna()) | set(self.df["sale_key"].dropna())
                 | set(self.mtd_df["sale_key"].dropna()))
        if self.locked_sale:
            sales = {self.locked_sale}
        elif self._active_sale():
            sales = {self._active_sale()}
        tgt = dict(zip(self.targets["sale_key"], self.targets["target"])) if not self.targets.empty else {}
        rows = []
        # เลือกเซลส์รายคนอยู่ → แสดงเฉพาะคนนั้น ; ดูทั้งหมด → รวมกลุ่ม
        group = (lambda k: k) if self._active_sale() else sale_group
        of_group = lambda frame, g: frame[frame["sale_key"].map(group) == g] if len(frame) else frame
        for s in {group(k) for k in sales}:
            t = of_group(self.today_df, s)
            m = of_group(self.mtd_df, s)
            d = of_group(self.df, s)
            cnt, amt = len(t), float(t["goods"].sum())
            rows.append({"sale": s, "cnt": cnt, "amt": amt, "avg": (amt / cnt) if cnt else 0.0,
                         "mtd": float(m["goods"].sum()),
                         "target": float(sum((v or 0) for k, v in tgt.items() if group(k) == s)),
                         "outstanding": float(d["outstanding"].sum()),
                         "pending_po": int(d["status"].isin(["Pending PU", "PO In Progress"]).sum())})
        rows.sort(key=lambda r: (-r["amt"], -r["pending_po"], r["sale"]))

        inner_x, inner_w = x + S(16), w - S(32)
        weights = [2, 1, 2, 2, 2, 4, 2, 2]
        tot = float(sum(weights))
        cols, acc = [], 0.0
        for wt in weights:
            cols.append((inner_x + inner_w * acc / tot, inner_x + inner_w * (acc + wt) / tot))
            acc += wt
        heads = ["เซลส์", f"SO {self.period_text}", f"ยอด{self.period_text}", "เฉลี่ย/บิล", "ยอดจอง MTD", "% เป้าเดือน", "ค้างชำระ", "SO ติดจัดซื้อ"]
        for i, h in enumerate(heads):
            if i in (0, 5):
                bc.text(cols[i][0] + S(6), cy, h, size=10, fill="#6B7280")
            else:
                bc.text(cols[i][1] - S(6), cy, h, size=10, fill="#6B7280", anchor="ne")
        cy += S(26)
        bc.line(inner_x, cy - S(4), inner_x + inner_w, cy - S(4))
        if not rows:
            bc.text(x + w / 2, cy + S(6), "— ไม่มีข้อมูล —", size=10, fill="#9CA3AF", anchor="n")
            cy += S(40)
        for ri, r in enumerate(rows):
            sel = (self.sale_pick == r["sale"])
            rh = S(38)
            if sel:
                bc.rrect(inner_x, cy, inner_x + inner_w, cy + rh - S(4), r=S(8), fill="#EFF6FF")
            tag = f"sale_{ri}"
            bc.text(cols[0][0] + S(6), cy + S(8), r["sale"], size=11, bold=True, tags=(tag,))
            bc.tag_click(tag, lambda s=r["sale"]: self._pick_sale(s))
            for ci, val, bold in ((1, str(r["cnt"]), False), (2, _fmt(r["amt"], 0), True),
                                  (3, _fmt(r["avg"], 0), False), (4, _fmt(r["mtd"], 0), False)):
                bc.text(cols[ci][1] - S(6), cy + S(8), val, size=11, bold=bold, anchor="ne")
            # % เป้าเดือน
            bx0, bx1 = cols[5][0] + S(6), cols[5][1] - S(6)
            if r["target"] > 0:
                pct = r["mtd"] / r["target"]
                bc.bar(bx0, cy + S(14), (bx1 - bx0) - S(50), S(8), pct, color="#16A34A" if pct >= 1 else "#1D4ED8")
                bc.text(bx1, cy + S(8), f"{pct * 100:.0f}%", size=10, fill="#374151", anchor="ne")
            else:
                bc.text(bx0, cy + S(9), "ไม่ได้ตั้งเป้า", size=9, fill="#9CA3AF")
            bc.text(cols[6][1] - S(6), cy + S(8), _fmt(r["outstanding"], 0) if r["outstanding"] > 0.5 else "0",
                    size=11, fill="#B45309" if r["outstanding"] > 0.5 else "#6B7280", anchor="ne")
            n = r["pending_po"]
            bc.badge(cols[7][1] - S(6), cy + S(5), n, "#DCFCE7" if n == 0 else ("#FFEDD5" if n <= 2 else "#FEE2E2"),
                     "#166534" if n == 0 else ("#C2410C" if n <= 2 else "#B91C1C"), size=10, anchor="ne", padx=10, pady=2)
            cy += rh
            bc.line(inner_x, cy - S(4), inner_x + inner_w, cy - S(4), fill="#F3F4F6")
        if len(rows) > 1:
            total = total_row(rows)
            company = (self.cycle or {}).get("company_target")
            target = company or sum(r["target"] for r in rows)
            bc.rrect(inner_x, cy, inner_x + inner_w, cy + S(34), r=S(8), fill="#E0E7FF")
            bc.text(cols[0][0] + S(6), cy + S(8), "รวม", size=11, bold=True)
            for ci, val in ((1, str(total["cnt"])), (2, _fmt(total["amt"], 0)), (3, _fmt(total["avg"], 0)),
                            (4, _fmt(total["mtd"], 0)), (6, _fmt(total["outstanding"], 0)), (7, str(total["pending_po"]))):
                bc.text(cols[ci][1] - S(6), cy + S(8), val, size=11, bold=True, anchor="ne")
            bx0, bx1 = cols[5][0] + S(6), cols[5][1] - S(6)
            if target:
                pct = total["mtd"] / target
                bc.bar(bx0, cy + S(13), (bx1 - bx0) - S(190), S(8), pct, color="#16A34A" if pct >= 1 else "#1D4ED8")
                note = f"{pct * 100:.0f}% ของ{'เป้าบริษัท' if company else 'เป้ารวม'} {target / 1e6:.2f} ล้าน"
                bc.text(bx1, cy + S(8), note, size=10, bold=True, anchor="ne")
            cy += S(40)
        _, bb = bc.text(inner_x, cy + S(2),
                        f"ยอดจอง = SO ของ{self.acc_name} ตามที่ระบุในใบ SO (ไม่รวมยกเลิก/ถูกตีกลับ/รออนุมัติ) · "
                        "% เป้าเดือน = ยอดจอง MTD ÷ เป้าของเซลส์ · ไม่ใช่ยอดวัดเป้า KPI (ดูที่ Sale Revenue Report ซึ่งวัดจากใบจ่ายค่าคอม)",
                        size=9, fill="#6B7280", width=inner_w)
        bottom = bb[3] + S(12)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    def _pick_sale(self, s):
        self.sale_pick = None if self.sale_pick == s else s
        self.render()

    # ---------- 2) money tracking ----------
    # ---------- รอจัดซื้อรับงาน: ให้เซลส์เห็นงานที่ค้างและตามจัดซื้อเอง ----------
    MAX_WAIT_ROWS = 12

    def _wait_scope(self):
        s = self._active_sale()
        df = self.wait_df
        if df.empty:
            return df
        df = df[~df["sale_key"].isin(NON_COMMISSION_SALE_KEYS)]      # งานบริษัท (CT / Sale Center) ไม่ใช่งานที่เซลส์ต้องตาม
        return df if s is None else df[df["sale_key"] == s]

    def _draw_wait(self, x, y, w):
        bc = self.board
        S = bc.S
        df = self._wait_scope()
        late = df[df["level"] == "red"] if len(df) else df
        bg = self._card_bg(x, y, w)
        title = f"รอจัดซื้อรับงาน · {len(df)} ใบ" + (f" · เกิน SLA {len(late)} ใบ" if len(late) else "")
        cy = self._card_header(x, y, w, title, f"นับจากวันเปิด SO · {pu_wait.rule_text(self.rules)} · เกินแล้วขึ้นแดง ตามจัดซื้อได้เลย")
        if len(df) == 0:
            bc.text(x + w / 2, cy + S(4), "ไม่มีงานค้างรอจัดซื้อรับงาน", size=10, fill="#9CA3AF", anchor="n")
            bottom = cy + S(40)
            bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
            return bottom
        if self._active_sale() is None:                        # ดูทั้งทีม: สรุปรายเซลส์ (แดง = มีงานเกิน SLA)
            groups = df.assign(g=df["sale_key"].map(sale_group))
            bx = x + S(16)
            for g, part in sorted(groups.groupby("g"), key=lambda kv: -len(kv[1])):
                n_late = int((part["level"] == "red").sum())
                label = f"{g}  {len(part)}" + (f" (เกิน {n_late})" if n_late else "")
                tw = bc.font(9, True).measure(label) + S(22)
                if bx + tw > x + w - S(16):
                    bx, cy = x + S(16), cy + S(28)
                bc.badge(bx, cy, label, "#FEE2E2" if n_late else "#EEF2FF", "#B91C1C" if n_late else "#1E3A8A", size=9, padx=9, pady=3)
                bx += tw + S(6)
            cy += S(32)
        from so_overview import TYPE_STYLE
        row_h = S(30)
        for r in df.head(self.MAX_WAIT_ROWS).itertuples():
            red = r.level == "red"
            tag = f"wait_{r.so_number}"
            bc.rect(x + S(10), cy, x + w - S(10), cy + row_h, fill="#FEF2F2" if red else "white", outline="", tags=(tag,))
            ty = cy + S(7)
            bc.text(x + S(18), ty, r.so_number, size=10, bold=True, tags=(tag,))
            style = TYPE_STYLE.get(r.ptype, TYPE_STYLE["ไม่ทราบ"])
            bc.badge(x + w * 0.17, cy + S(4), r.ptype, style[0], style[1], size=8, padx=6, pady=1, tags=(tag,))
            bc.text(x + w * 0.27, ty, clean_text(r.customer_name) or "-", size=9, fill="#6B7280", width=w * 0.27, tags=(tag,))
            bc.text(x + w * 0.56, ty, r.sale_key or "-", size=9, fill="#374151", tags=(tag,))
            bc.text(x + w * 0.70, ty, f"{r.goods:,.0f}", size=10, bold=True, anchor="ne", tags=(tag,))
            due = "-" if pd.isna(r.delivery) else f"ส่ง {r.delivery.day:02d}/{r.delivery.month:02d}"
            bc.text(x + w * 0.73, ty, due, size=9, fill="#6B7280", tags=(tag,))
            if red:
                bc.text(x + w - S(76), ty, f"เกิน SLA {int(r.over)} วัน", size=9, bold=True, fill="#B91C1C", anchor="ne", tags=(tag,))
            sev = SEV["red" if red else r.level]
            bc.badge(x + w - S(18), cy + S(4), r.label, sev[1], sev[2], size=9, anchor="ne", padx=8, pady=2, tags=(tag,))
            bc.line(x + S(10), cy + row_h, x + w - S(10), cy + row_h)
            bc.tag_click(tag, lambda so=r.so_number: self._open_detail(so))
            cy += row_h
        if len(df) > self.MAX_WAIT_ROWS:
            bc.text(x + w / 2, cy + S(8), f"และอีก {len(df) - self.MAX_WAIT_ROWS} ใบ (เกิน SLA แสดงก่อน) · ดูครบในตาราง SO แบบเต็ม",
                    size=9, fill="#6B7280", anchor="n")
            cy += S(28)
        bottom = cy + S(10)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    def _draw_money(self, x, y, w):
        bc = self.board
        S = bc.S
        df = self._scope_df()
        owe = df[df["outstanding"] > TOL] if len(df) else df
        total = float(owe["outstanding"].sum()) if len(owe) else 0.0
        bg = self._card_bg(x, y, w)
        cy = self._card_header(x, y, w, f"ติดตามเงิน · ค้างชำระ {total:,.0f}", "เรียงตามวันส่งที่ใกล้สุด · ต้องเก็บก่อนปล่อยของ")
        if len(owe) == 0:
            bc.text(x + w / 2, cy + S(4), "ไม่มีงานค้างชำระ", size=10, fill="#9CA3AF", anchor="n")
            bottom = cy + S(40)
            bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
            return bottom
        gap = S(10)
        cw = (w - S(32) - gap * (MONEY_CARDS - 1)) / MONEY_CARDS
        ch = S(124)
        for i, r in enumerate(owe.sort_values(["n", "so_number"]).head(MONEY_CARDS).itertuples()):
            cx = x + S(16) + i * (cw + gap)
            unpaid = r.paid <= 0.005
            red = unpaid and r.n <= 2
            bc.rrect(cx, cy, cx + cw, cy + ch, r=S(10), fill="white", outline="#FCA5A5" if red else "#E5E7EB")
            bc.text(cx + S(12), cy + S(10), r.so_number, size=11, bold=True)
            bc.badge(cx + cw - S(10), cy + S(8), _d_label(int(r.n)) + (" · ยังไม่ชำระ" if red else ""),
                     "#FEE2E2" if red else "#E5E7EB", "#B91C1C" if red else "#4B5563", size=9, anchor="ne", padx=7, pady=2)
            bc.text(cx + S(12), cy + S(34), f"{clean_text(r.customer_name) or '-'} · {r.sale_key or '-'}", size=9, fill="#6B7280", width=cw - S(24))
            bc.text(cx + S(12), cy + S(62), "คงเหลือ", size=9, fill="#6B7280")
            bc.text(cx + cw - S(12), cy + S(56), _fmt(r.outstanding), size=14, bold=True, anchor="ne")
            pct = (r.paid / r.required) if r.required > TOL else 0.0
            bc.bar(cx + S(12), cy + S(86), cw - S(24), S(8), pct, color="#166534")
            bc.text(cx + S(12), cy + S(100), f"ชำระแล้ว {pct * 100:.0f}% · ส่ง {r.delivery.day:02d}/{r.delivery.month:02d}", size=9, fill="#6B7280")
        bottom = cy + ch + S(14)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---------- 3) SO list ----------
    def _chips_and_filter(self, df):
        """คืน (df ที่กรองตามชิป, dict ชิป→จำนวน)"""
        me = self.locked_sale or (self.app_container.current_user_key if getattr(
            self.app_container, "current_user_role", "") == "Sale" else None)
        masks = {
            "all": pd.Series(True, index=df.index),
            "urgent": df["level"] == "urgent",
            "watch": df["level"] == "watch",
            "today": df["n"] == 0,
            "overdue": df["reasons"].apply(lambda rs: any(c == "DL-03" for c, _ in rs)),
            "owe": df["outstanding"] > TOL,
            "dq": df["dq_diff"].notna(),
        }
        if me and not self.locked_sale:
            masks["mine"] = df["sale_key"] == me
        counts = {k: int(m.sum()) for k, m in masks.items()}
        return df[masks.get(self.chip, masks["all"])], counts

    def _list_base(self):
        base = self._scope_df()
        if self.sale_pick and len(base):
            base = base[(base["sale_key"] == self.sale_pick) | (base["sale_key"].map(sale_group) == self.sale_pick)]
        return base

    def _draw_list(self, x, y, w):
        bc = self.board
        S = bc.S
        base = self._list_base()
        bg = self._card_bg(x, y, w)
        bc.text(x + S(16), y + S(12), f"รายการ SO · {len(base)} ใบ", size=13, bold=True)
        if base.empty:
            bc.text(x + w / 2, y + S(60), "— ไม่มี SO ในขอบเขตรายงาน —", size=10, fill="#9CA3AF", anchor="n")
            bottom = y + S(110)
            bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
            return bottom
        shown, counts = self._chips_and_filter(base)
        chip_defs = [("all", "ทั้งหมด"), ("urgent", "ด่วน"), ("watch", "เฝ้าระวัง"), ("mine", "ของฉัน"),
                     ("today", "ส่งวันนี้"), ("overdue", "เกินกำหนด"), ("owe", "ค้างชำระ"), ("dq", "ยอดต่าง")]
        cx = x + w - S(16)
        for key, label in reversed(chip_defs):               # วาดจากขวาไปซ้าย
            if key not in counts:
                continue
            on = (self.chip == key)
            txt = f"{label} {counts[key]}"
            f = bc.font(10, on)
            cwid = f.measure(txt) + S(26)
            tag = f"chip_{key}"
            bc.rrect(cx - cwid, y + S(8), cx, y + S(8) + S(28), r=S(14), fill="#111827" if on else "white",
                     outline="#111827" if on else "#D1D5DB", tags=(tag,))
            bc.canvas.create_text(cx - cwid / 2, y + S(22), text=txt, font=f, fill="white" if on else "#374151", tags=(tag,))
            bc.tag_click(tag, lambda k=key: self._set_chip(k))
            cx -= cwid + S(6)
        _, bb = bc.text(x + S(16), y + S(44),
                        "เรียงตามความเสี่ยง → วันส่ง → มูลค่า · สีแถบซ้าย = ระดับความเสี่ยง · ใต้ badge คือเหตุหลัก · คลิกเลข SO เพื่อดูรายละเอียด",
                        size=9, fill="#6B7280", width=w - S(32))
        cy = bb[3] + S(10)

        order = {"urgent": 0, "watch": 1, "normal": 2}
        shown = shown.assign(_o=shown["level"].map(order)).sort_values(["_o", "delivery", "goods"], ascending=[True, True, False])

        inner_x, inner_w = x + S(16), w - S(32)
        spec = [("SO", 11, "w"), ("ความเสี่ยง", 19, "w"), ("ลูกค้า", 19, "w"), ("เซลส์", 8, "w"), ("จัดซื้อ (PU)", 9, "w"),
                ("ยอดสินค้า", 9, "e"), ("ค่าบริการ", 8, "e"), ("รวมสุทธิ (VAT)", 13, "e"), ("ชำระ", 9, "w"), ("วันส่ง", 9, "w")]
        tot = float(sum(s[1] for s in spec))
        edge = S(10)       # ที่ให้แถบสีซ้าย
        avail = inner_w - edge
        xs, acc = [], 0.0
        for _, wt, _a in spec:
            xs.append((inner_x + edge + avail * acc / tot, inner_x + edge + avail * (acc + wt) / tot))
            acc += wt
        for i, (h, _wt, a) in enumerate(spec):
            if a == "e":
                bc.text(xs[i][1] - S(6), cy, h, size=10, fill="#6B7280", anchor="ne")
            else:
                bc.text(xs[i][0] + S(6), cy, h, size=10, fill="#6B7280")
        cy += S(24)
        bc.line(inner_x, cy - S(4), inner_x + inner_w, cy - S(4))
        if shown.empty:
            bc.text(x + w / 2, cy + S(10), "— ไม่มีรายการตามตัวกรองนี้ —", size=10, fill="#9CA3AF", anchor="n")
            cy += S(50)
        for r in shown.itertuples():
            lv = LEVEL_STYLE[r.level]
            top = cy
            ty = top + S(8)
            so_size = 11
            while so_size > 8 and bc.font(so_size, True).measure(str(r.so_number)) > (xs[0][1] - xs[0][0]) - S(10):
                so_size -= 1                      # เลข SO ยาวผิดปกติ ย่อให้พอดีคอลัมน์ ไม่ล้นไปทับป้ายความเสี่ยง
            tag = f"so_{r.Index}"
            bc.text(xs[0][0] + S(6), ty, r.so_number, size=so_size, bold=True, fill="#1D4ED8", tags=(tag,))
            bc.tag_click(tag, lambda so=r.so_number: self._open_detail(so))
            # ความเสี่ยง: ป้าย + เหตุหลัก
            label = lv[0] + (f" · {len(r.reasons)} เหตุ" if len(r.reasons) > 1 else "")
            bw, bh = bc.badge(xs[1][0] + S(6), ty - S(2), label, lv[1], lv[2], size=9, padx=8, pady=2)
            risk_bottom = ty - S(2) + bh
            if r.reasons:
                _, bb = bc.text(xs[1][0] + S(6), risk_bottom + S(2), f"{r.reasons[0][0]} {r.reasons[0][1]}", size=9,
                                fill="#6B7280", width=(xs[1][1] - xs[1][0]) - S(12))
                risk_bottom = bb[3]
            _, bb = bc.text(xs[2][0] + S(6), ty, clean_text(r.customer_name) or "-", size=10, width=(xs[2][1] - xs[2][0]) - S(12))
            cust_bottom = bb[3]
            bc.text(xs[3][0] + S(6), ty, r.sale_key or "-", size=10)
            has_pu = bool(r.pu)
            bc.text(xs[4][0] + S(6), ty, r.pu if has_pu else UNASSIGNED, size=10, fill="#111827" if has_pu else "#B91C1C")
            bc.text(xs[5][1] - S(6), ty, _fmt(r.goods), size=10, anchor="ne")
            bc.text(xs[6][1] - S(6), ty, _fmt(r.service + r.ship) if (r.service + r.ship) else "0.00", size=10, anchor="ne")
            # รวมสุทธิ + ป้ายต่าง
            rx = xs[7][1] - S(6)
            _, bb = bc.text(rx, ty, _fmt(r.required), size=11, bold=True, anchor="ne")
            if r.dq_diff is not None and not pd.isna(r.dq_diff):
                bc.badge(bb[0] - S(6), ty - S(2), f"ต่าง {abs(r.dq_diff):,.0f}", "#FFEDD5", "#C2410C", size=9,
                         anchor="ne", padx=7, pady=2)
            # ชำระ
            if r.required <= TOL or r.outstanding <= TOL:
                pay = ("ครบ", "#DCFCE7", "#166534")
            elif r.paid <= 0.005:
                pay = ("ยังไม่ชำระ", "#FEE2E2", "#B91C1C")
            else:
                pay = (f"มัดจำ {round(r.paid / r.required * 100)}%", "#DBEAFE", "#1D4ED8")
            bc.badge(xs[8][0] + S(6), ty - S(2), pay[0], pay[1], pay[2], size=9, padx=8, pady=2)
            # วันส่ง
            sev = SEV[_severity(int(r.n))]
            _, bb = bc.text(xs[9][0] + S(6), ty, f"{r.delivery.day:02d}/{r.delivery.month:02d}", size=10)
            bc.badge(bb[2] + S(6), ty - S(2), _d_label(int(r.n)), sev[1], sev[2], size=8, padx=6, pady=1)
            row_h = max(risk_bottom, cust_bottom, top + S(40)) - top + S(12)
            bc.rect(inner_x, top + S(2), inner_x + S(4), top + row_h - S(4), fill=lv[3])
            cy = top + row_h
            bc.line(inner_x, cy - S(2), inner_x + inner_w, cy - S(2), fill="#F3F4F6")
        # แถวรวม
        cy += S(4)
        bc.text(xs[0][0] + S(6), cy, "รวม", size=11, bold=True)
        for col, val in ((5, shown["goods"].sum() if len(shown) else 0),
                         (6, (shown["service"] + shown["ship"]).sum() if len(shown) else 0),
                         (7, shown["required"].sum() if len(shown) else 0)):
            bc.text(xs[col][1] - S(6), cy, _fmt(val), size=11, bold=True, anchor="ne")
        cy += S(24)
        bc.text(inner_x + inner_w - S(6), cy,
                f"ชำระแล้ว {shown['paid'].sum() if len(shown) else 0:,.2f} · ค้างชำระ {shown['outstanding'].sum() if len(shown) else 0:,.2f}",
                size=10, bold=True, fill="#166534", anchor="ne")
        cy += S(30)
        bottom = cy + S(10)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    def _set_chip(self, key):
        self.chip = key
        self.render()

    # ---------------------------------------------------------------- export
    def export_excel(self):
        base = self._list_base()
        shown, _ = self._chips_and_filter(base) if len(base) else (base, {})
        if shown.empty and self.today_df.empty and self.mtd_df.empty:
            messagebox.showinfo("ไม่มีข้อมูล", "ไม่มีรายการให้ Export", parent=self)
            return
        lvname = {"urgent": "ด่วน", "watch": "เฝ้าระวัง", "normal": "ปกติ"}
        if shown.empty:
            shown = self.df.iloc[0:0]
        out = pd.DataFrame({
            "เลขที่ SO": shown["so_number"], "ระดับความเสี่ยง": shown["level"].map(lvname),
            "เหตุ": shown["reasons"].apply(lambda rs: " | ".join(f"{c} {t}" for c, t in rs)),
            "ลูกค้า": shown["customer_name"], "เซลส์": shown["sale_key"], "ผู้รับงาน (PU)": shown["pu"].fillna(UNASSIGNED),
            "ยอดสินค้า": shown["goods"], "ค่าบริการ+ขนส่ง": shown["service"] + shown["ship"],
            "รวมสุทธิ (VAT)": shown["required"], "ชำระแล้ว": shown["paid"], "ค้างชำระ": shown["outstanding"],
            "ยอดต่างจากสูตร": shown["dq_diff"],
            "วันส่ง": shown["delivery"].apply(lambda d: f"{d.day:02d}/{d.month:02d}/{d.year + 543}"),
            "D-x": shown["n"].apply(lambda n: _d_label(int(n))),
        })
        rep = self._report_date()
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
                                            initialfile=f"รายงานฝ่ายขาย_{rep.strftime('%Y%m%d')}.xlsx", parent=self)
        if path:
            try:
                s = self._active_sale()
                period = self.today_df if s is None else self.today_df[self.today_df["sale_key"] == s]
                detail = pd.DataFrame({
                    self.basis_var.get(): period["rec_date"].apply(rf.th_date), "เลขที่ SO": period["so_number"],
                    "ลูกค้า": period["customer_name"], "เซลส์": period["sale_key"], "ยอดสินค้า": period["goods"],
                    "ค่าบริการตัด/เจาะ": period["service"], "ค่าขนส่ง": period["ship"], "ชำระแล้ว": period["paid"],
                })
                with pd.ExcelWriter(path, engine="openpyxl") as xw:
                    self._summary().to_excel(xw, index=False, sheet_name="สรุปยอด")
                    self._score_sheet().to_excel(xw, index=False, sheet_name="รายเซลส์")
                    detail.to_excel(xw, index=False, sheet_name="SO ตามช่วง")
                    out.to_excel(xw, index=False, sheet_name="รายการ SO ณ ตอนนี้")
                    for ws in xw.sheets.values():
                        for col in ws.columns:
                            ws.column_dimensions[col[0].column_letter].width = 22
                            for cell in col[1:]:
                                if isinstance(cell.value, float):
                                    cell.number_format = "#,##0.00"
                messagebox.showinfo("สำเร็จ", f"บันทึกไฟล์แล้ว:\n{path}", parent=self)
            except Exception as e:
                messagebox.showerror("Error", f"บันทึกไฟล์ไม่สำเร็จ: {e}", parent=self)

    # --------------------------------------------------------------- refresh
    def _schedule_refresh(self):
        try:
            self.after(AUTO_REFRESH_MS, self._auto_refresh)
        except Exception:
            pass

    def _auto_refresh(self):
        try:
            if not self.winfo_exists():
                return
            if self.winfo_ismapped():
                self.filter.roll_over()                   # เปิดค้างข้ามวัน → เลื่อนช่วงของปุ่มด่วนเอง
                self.load_data(silent=True)
            self._schedule_refresh()
        except Exception:
            pass
