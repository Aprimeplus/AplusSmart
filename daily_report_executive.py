# daily_report_executive.py
# Daily Report ใหม่ — มุมมอง "ภาพรวมผู้บริหาร" (เฟส 3 ต่อจาก daily_report_purchasing.py และ daily_report_sales.py)
# ใช้ตัวโหลด/กติกาชุดเดียวกับสองกระดานนั้น (load_scope, risk_reasons) เพื่อให้ตัวเลขตรงกันทุกหน้า วาดด้วย Canvas (เร็ว)
#
# นิยาม (ปรับได้ที่ค่าคงที่ด้านล่าง / ให้ PM ยืนยัน):
#   ยอดขายวันนี้ / ยอดสะสมรอบเดือน (MTD) = ยอดจอง (SO ที่บันทึกและอนุมัติแล้ว ก่อน VAT) — ไม่ใช่ยอดวัดเป้า KPI (หน้า Sale Revenue Report วัดจากใบจ่ายค่าคอม)
#   รอบและเป้าอ่านจากตาราง commission_cycle (commission_cycle.py) ; รอบที่ยังไม่ตั้งเป้าใช้ผลรวม sales_target ของเซลส์ที่ Active · เป้าวัน = เป้ารวม ÷ วันทำงานในรอบ
#   วันทำงาน = WORK_WEEKDAYS (จันทร์–เสาร์) ไม่รวมวันหยุดบริษัท (ตาราง company_holidays) · ยอดที่ "ควรได้" นับตามวันทำงานเช่นเดียวกัน
#   เงินรับวันนี้ = เงินที่บันทึกรับในวันที่รายงานจริง (งวดแรก payment1 + งวดหลัง payment2) ไม่ใช่ยอดชำระสะสมของงานค้าง
#   Blended GM (forecast) = ถ่วงน้ำหนักด้วยยอดขาย: SO ที่ PO ครบใช้ (ขาย−ต้นทุน PO) จริง, SO ที่ยังไม่เปิด PO ครบประมาณด้วย GM ของส่วนที่ยืนยัน (ต้นทุน PO ไม่รวมค่าคอม/ค่าธรรมเนียมอื่น)
#   ยอดต่าง (DQ-01) ใช้สูตรที่รวมค่าขนส่ง (ต้นแบบ PM ลืมค่าขนส่ง ทำให้ติดป้ายผิดทุกใบที่มีค่าขนส่ง)
import tkinter as tk
from tkinter import messagebox, filedialog
from datetime import date, datetime, timedelta
import traceback

import pandas as pd
from customtkinter import (CTkFrame, CTkLabel, CTkButton, CTkFont, CTkToplevel, CTkEntry, CTkScrollableFrame)

from canvas_board import BoardCanvas, clean_text
import daily_report_sales as drs
import commission_cycle as cc
import report_filter as rf
from daily_report_sales import load_scope, sale_group, sold_between, sold_in_cycle, LEVEL_STYLE, _SQL_TARGETS, _cycle_start, _fmt
from daily_report_purchasing import COLS, UNASSIGNED, _d_label, load_board

WORK_WEEKDAYS = (0, 1, 2, 3, 4, 5)       # จันทร์=0 … เสาร์=5 (ตัดเสาร์ออกถ้าบริษัทไม่ทำงานเสาร์)
TODO_ROWS = 8                            # จำนวนรายการใน "ต้องทำวันนี้"
AUTO_REFRESH_MS = 5 * 60 * 1000

_SQL_CASH = """
SELECT COALESCE(SUM(CASE WHEN payment1_date BETWEEN %(d1)s AND %(d2)s THEN payment1_amount ELSE 0 END), 0) AS p1,
       COALESCE(SUM(CASE WHEN payment2_date BETWEEN %(d1)s AND %(d2)s THEN payment2_amount ELSE 0 END), 0) AS p2,
       COUNT(DISTINCT so_number) FILTER (WHERE payment1_date BETWEEN %(d1)s AND %(d2)s
                                            OR payment2_date BETWEEN %(d1)s AND %(d2)s) AS n
FROM commissions
WHERE is_active = 1 AND status NOT IN ('Cancelled', 'Cancelled by PU')
"""

# ต้นทุนจาก PO (ไม่รวมใบที่ยกเลิก/ถูกตีกลับ) ต่อ SO ที่บันทึกในรอบ — ใช้คำนวณ Gross Margin
_SQL_GM = """
SELECT x.so_number, x.status, x.goods, COALESCE(po.cost, 0) AS cost
FROM (SELECT DISTINCT ON (c.so_number) c.so_number, c.status, COALESCE(c.sales_service_amount, 0) AS goods
      FROM commissions c
      WHERE c.is_active = 1 AND c.status NOT IN (__EXCL__)
        AND c.bill_date::date BETWEEN %(d1)s AND %(d2)s
      ORDER BY c.so_number, c.id DESC) x
LEFT JOIN (SELECT so_number, SUM(total_cost) AS cost FROM purchase_orders
            WHERE status NOT IN ('Cancelled', 'Cancelled by PU', 'Rejected', 'Rejected by SM')
            GROUP BY so_number) po ON po.so_number = x.so_number
""".replace("__EXCL__", drs._EXCL_SQL)
# อัตราค่าคอมจริงเฉลี่ยจากรอบจ่ายล่าสุด 3 รอบ = ค่าคอมที่จ่ายจริง ÷ ยอดขายที่ใช้คิดคอม (นิ่งแล้ว เพราะจ่ายไปแล้ว)
_SQL_COMM_RATE = """
SELECT commission_year AS y, commission_month AS m, SUM(total_sales) AS sales, SUM(final_commission) AS comm
FROM commission_payout_logs
WHERE commission_year IS NOT NULL AND commission_month IS NOT NULL
GROUP BY commission_year, commission_month
ORDER BY commission_year DESC, commission_month DESC
LIMIT 3
"""
# ตัวเลขที่ "นิ่งแล้ว" ของ SO ที่จ่ายค่าคอมแล้ว = ที่บันทึกไว้ในประวัติการจ่ายตอนปิดรอบ (ยอดขายหลังหักส่วนเกิน, กำไรสุทธิ)
_SQL_FROZEN = """
SELECT id, final_commission, detail_json
FROM commission_payout_logs
WHERE commission_year IS NOT NULL AND (commission_year * 12 + commission_month) >= %(ym)s
"""
GM_OPEN_STATUSES = ("Pending PU", "PO In Progress")   # ยังเปิด PO ไม่ครบ → ต้นทุนยังไม่นิ่ง ใช้ประมาณการ


def commission_rate(rounds):
    """อัตราค่าคอมเฉลี่ยถ่วงน้ำหนัก = Σค่าคอมที่จ่าย ÷ Σยอดขายที่ใช้คิด ของรอบที่ส่งมา [(ยอดขาย, ค่าคอม)] ; ไม่มีข้อมูล = None"""
    rounds = list(rounds)                      # รับ iterator ได้ (zip) — วนสองรอบ
    sales = sum(float(a or 0) for a, _ in rounds)
    comm = sum(float(b or 0) for _, b in rounds)
    return (comm / sales) if sales > 0 else None


def frozen_from_logs(logs):
    """logs = [(final_commission, detail_json)] → {so_number: (ยอดขาย, กำไรสุทธิ, ค่าคอมที่แบ่งให้ SO นี้)}
    ค่าคอมของแต่ละใบจ่าย (ต่อเซลส์ต่อรอบ) แบ่งให้แต่ละ SO ตามสัดส่วนยอดขายใน SO ของใบจ่ายนั้น (Plan A มีค่าคอมต่อ SO อยู่แล้ว แต่ใช้วิธีเดียวกันเพื่อให้ผลรวมตรงกับที่จ่ายจริง)"""
    import json
    out = {}
    for comm, dj in logs:
        try:
            o = dj if isinstance(dj, dict) else json.loads(dj)
            bd = o.get("breakdown") or []
        except Exception:
            continue
        items = []
        for r in bd:
            so = r.get("SO Number") or r.get("so_number")
            sales = r.get("ยอดขาย", r.get("ยอดขายรวม"))
            profit = r.get("กำไรสุทธิ", r.get("กำไร"))      # Plan C เก็บเป็น "กำไร"
            if so and sales is not None and profit is not None:
                items.append((str(so), float(sales), float(profit)))
        tot = sum(a for _, a, _ in items)
        for so, sales, profit in items:
            out[so] = (sales, profit, (float(comm or 0) * sales / tot) if tot > 0 else 0.0)
    return out


def blend_gm(rows, rate=None, frozen=None):
    """Blended Gross Margin (forecast) ของ SO ที่จองในรอบ. rows = [(เลข SO, สถานะ, ยอดขาย, ต้นทุน PO)]
    3 กลุ่ม:
      นิ่งแล้ว  = SO ที่จ่ายค่าคอมแล้ว (อยู่ใน frozen) ใช้ยอดขาย/กำไรสุทธิ/ค่าคอมที่บันทึกตอนจ่าย — ไม่เปลี่ยนอีก
      ยืนยัน   = PO ครบ ยังไม่จ่ายคอม ใช้ ยอดขาย−ต้นทุน PO และประมาณค่าคอมด้วย rate
      ประมาณ  = ยังไม่เปิด PO ครบ ใช้ GM ของสองกลุ่มบน
    คืนค่าก่อนคอม (before) และหลังคอม (after) เป็นสัดส่วน None ถ้าประมาณไม่ได้"""
    frozen = frozen or {}
    sf = pf = cf = 0.0          # นิ่ง: ยอดขาย กำไร ค่าคอม
    sc = gc = 0.0               # ยืนยัน
    sp = 0.0                    # ประมาณ
    nf = nc = np_ = 0
    for so, st, sales, cost in rows:
        sales, cost = float(sales or 0), float(cost or 0)
        if so in frozen:
            fs, fp, fc = frozen[so]
            sf += fs; pf += fp; cf += fc; nf += 1
        elif st not in GM_OPEN_STATUSES and cost > 0 and sales > 0:
            sc += sales; gc += sales - cost; nc += 1
        elif sales > 0:
            sp += sales; np_ += 1
    total = sf + sc + sp
    known = sf + sc
    gm_known = ((pf + gc) / known) if known > 0 else None
    if total <= 0 or gm_known is None:
        return dict(before=None, after=None, locked_share=0.0, coverage=0.0, sales_total=total, n_locked=nf, n_conf=nc, n_fc=np_,
                    gp_before=0.0, gp_after=None)
    gp_before = pf + gc + sp * gm_known
    comm = cf + ((rate or 0.0) * (sc + sp))
    return dict(before=gp_before / total, after=((gp_before - comm) / total) if rate is not None or cf > 0 else None,
                locked_share=sf / total, coverage=known / total, sales_total=total, n_locked=nf, n_conf=nc, n_fc=np_,
                gp_before=gp_before, gp_after=gp_before - comm)


# ----------------------------------------------------------------------------- ฟังก์ชันล้วน (มีเทสต์)
def cycle_bounds(rep):
    """(วันเริ่มรอบ, วันสุดท้ายของรอบ) ที่ครอบวันที่รายงาน — รอบ 26–25 หรือเดือนปฏิทินตาม drs.CYCLE_START_DAY"""
    start = _cycle_start(rep)
    if drs.CYCLE_START_DAY <= 1:
        nxt = (start.replace(day=28) + timedelta(days=4)).replace(day=1)
        return start, nxt - timedelta(days=1)
    y, m = (start.year + 1, 1) if start.month == 12 else (start.year, start.month + 1)
    return start, date(y, m, drs.CYCLE_START_DAY - 1)


def working_days(start, end, holidays=()):
    hol = set(holidays)
    out, d = [], start
    while d <= end:
        if d.weekday() in WORK_WEEKDAYS and d not in hol:
            out.append(d)
        d += timedelta(days=1)
    return out


def daily_target(total_target, work_days):
    return (total_target / len(work_days)) if work_days else 0.0


def expected_to_date(total_target, work_days, rep):
    """ยอดที่ "ควรได้" ถึงวันที่รายงาน นับตามสัดส่วนวันทำงานที่ผ่านมา (รวมวันนี้)"""
    if not work_days:
        return 0.0
    return total_target * sum(1 for d in work_days if d <= rep) / len(work_days)


def concentration(amounts, k=3):
    """(สัดส่วนของ k รายการใหญ่สุด, ผลรวมรายการที่เหลือ, ผลรวมทั้งหมด) — ไม่มียอดคืน (0, 0, 0)"""
    vals = sorted((float(a) for a in amounts), reverse=True)
    total = sum(vals)
    if total <= 0:
        return 0.0, 0.0, 0.0
    top = sum(vals[:k])
    return top / total, total - top, total


def _thai_date(d):
    return f"{d.day:02d}/{d.month:02d}/{d.year + 543}"


def so_detail_sheet(sold):
    """รายใบ SO ที่ประกอบเป็นยอดสะสมรอบเดือน (ผลรวม "ยอดขายสินค้า" = ตัวเลขบนการ์ด MTD)"""
    x = sold.sort_values(["rec_date", "so_number"])
    return pd.DataFrame({
        "วันที่บิล": x["rec_date"].apply(_thai_date), "เลขที่ SO": x["so_number"],
        "ลูกค้า": x["customer_name"].apply(clean_text), "เซลส์": x["sale_key"], "สถานะ": x["status"],
        "ยอดขายสินค้า (ก่อน VAT)": x["goods"], "ค่าบริการตัด/เจาะ": x["service"].astype(float),
        "ค่าขนส่ง": x["ship"].astype(float), "ชำระแล้ว": x["paid"].astype(float),
    })


def so_detail_wait(wait):
    """SO ที่อยู่ในช่อง "รอจัดซื้อรับงาน" """
    return pd.DataFrame({
        "เลขที่ SO": wait["so_number"], "ลูกค้า": wait["customer_name"].apply(clean_text), "เซลส์": wait["sale_key"],
        "ยอดขายสินค้า (ก่อน VAT)": wait["sales_service_amount"], "ผู้รับงาน (PU)": wait["pu"].fillna(UNASSIGNED),
        "วันส่ง": wait["delivery"].apply(_thai_date), "D-x": wait["n"].apply(lambda n: _d_label(int(n))),
    })


def _format_sheet(ws):
    """จัดความกว้างคอลัมน์ ตรึงหัวตาราง และใส่รูปแบบตัวเลขให้อ่านง่าย"""
    from openpyxl.styles import Font
    for col in ws.columns:
        width = max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 3, 11), 55)
        for c in col[1:]:
            if isinstance(c.value, float):
                c.number_format = "#,##0.00" if abs(c.value) >= 1 or c.value == 0 else "0.0%"
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


# --------------------------------------------------------------------- ต้องให้ผู้บริหารเห็น (สเปกข้อ 5.1 / 7.1 ESC)
ESC_DEAL_MIN = 500_000                       # ดีลใหญ่ที่มีความเสี่ยง (ยอดค่าสินค้าก่อน VAT)
SALES_CODES = ("PY-01", "DQ-01")             # เหตุของฝ่ายขาย ; ที่เหลือ (DL-xx) เป็นของจัดซื้อ
URGENT_CODES = ("DL-03", "DL-04")


def team_counts(df):
    """{ฝ่าย: (SO ด่วน, SO เฝ้าระวัง)} — ใบเดียวนับได้ทั้งสองฝ่ายถ้ามีเหตุของทั้งคู่"""
    out = {}
    for team, mine in (("ฝ่ายขาย", lambda c: c in SALES_CODES), ("ฝ่ายจัดซื้อ", lambda c: c not in SALES_CODES)):
        urgent, watch = [], []
        for so, reasons in zip(df.get("so_number", []), df.get("reasons", [])):
            codes = [c for c, _ in reasons if mine(c)]
            if any(c in URGENT_CODES for c in codes):
                urgent.append(so)
            elif codes:
                watch.append(so)
        out[team] = (urgent, watch)
    return out


def urgent_work_days(delivery, opened, today, holidays=()):
    """ด่วนมาแล้วกี่วันทำงาน — เริ่มด่วนตั้งแต่ 1 วันก่อนวันส่ง (หรือวันเปิด SO ถ้าเปิดทีหลัง)"""
    since = delivery - timedelta(days=1)
    if opened is not None and not pd.isna(opened) and opened > since:
        since = opened
    if today <= since:
        return 0
    return len(working_days(since + timedelta(days=1), today, holidays))


def escalations(df, opened, director_sos, today, holidays=()):
    """รายการที่ถูกยกระดับ: [(เลข SO, [เหตุที่ยกระดับ])] เรียงจากเหตุมากและยอดมาก
    ข้อ "ด่วนแล้วไม่มีใครรับทราบเกิน 4 ชม." ยังทำไม่ได้ (ระบบไม่มีการบันทึกรับทราบ)"""
    why, value = {}, {}
    for r in df.itertuples():
        value[r.so_number] = float(r.goods)
        if r.level == "urgent":
            n = urgent_work_days(r.delivery, opened.get(r.so_number), today, holidays)
            if n > 1:
                why.setdefault(r.so_number, []).append(f"ด่วนติดต่อกัน {n} วันทำงาน")
        if r.level != "normal" and r.goods >= ESC_DEAL_MIN:
            why.setdefault(r.so_number, []).append(f"ดีล {r.goods:,.0f} มีความเสี่ยง")
    for so in director_sos:
        why.setdefault(so, []).append("รอผู้บริหารอนุมัติ PO")
    return sorted(why.items(), key=lambda kv: (-len(kv[1]), -value.get(kv[0], 0.0), kv[0]))


# ----------------------------------------------------------------------------- หน้าจอ
class ExecutiveDailyBoard(CTkFrame):
    def __init__(self, master, app_container, **kwargs):
        super().__init__(master, fg_color="#F3F4F6", **kwargs)
        self.app_container = app_container
        self.pg_engine = app_container.pg_engine
        self.df = pd.DataFrame()
        self.board_df = pd.DataFrame()          # งานบนกระดานจัดซื้อ (นับสถานะ/รอ MP)
        self.sold = pd.DataFrame()
        self.today_df = pd.DataFrame()
        self.cash = {"p1": 0.0, "p2": 0.0, "n": 0}
        self.gm = blend_gm([])
        self.comm_rate = None
        self.total_target = 0.0
        self.target_source = ""
        self.work_days = []
        self._stale_hidden = 0
        self.ref = date.today()                 # วันอ้างอิงของรอบคอม/กราฟ
        self.period_text = "วันนี้"
        self.period_target = 0.0
        self.esc, self.type_share = [], []
        self.cyc_start, self.cyc_end = cycle_bounds(date.today())

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        head = CTkFrame(self, fg_color="white", corner_radius=10)
        head.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 6))
        CTkLabel(head, text="ภาพรวมผู้บริหาร", font=CTkFont(size=18, weight="bold"), text_color="#111827").pack(
            side="left", padx=(16, 8), pady=10)
        CTkLabel(head, text="Daily Report · ยอดขาย & จัดซื้อ", font=CTkFont(size=12), text_color="#6B7280").pack(side="left")
        CTkButton(head, text="Export Excel", width=110, fg_color="white", text_color="#111827", border_width=1,
                  border_color="#D1D5DB", hover_color="#F3F4F6", command=self.export_excel).pack(side="right", padx=(6, 14))
        CTkButton(head, text="🔄 ดึงข้อมูลล่าสุด", width=130, fg_color="#1D4ED8", hover_color="#1E40AF",
                  command=self.load_data).pack(side="right", padx=6)
        CTkButton(head, text="ตั้งเป้ารอบ", width=100, fg_color="white", text_color="#111827", border_width=1,
                  border_color="#D1D5DB", hover_color="#F3F4F6", command=self.open_targets).pack(side="right", padx=6)
        self.cycle_lbl = CTkLabel(head, text="", font=CTkFont(size=12), text_color="#374151")
        self.cycle_lbl.pack(side="right", padx=(0, 14))
        CTkLabel(head, text="รอบ:", text_color="#6B7280").pack(side="right")

        bar = CTkFrame(self, fg_color="white", corner_radius=10)
        bar.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 6))
        self.filter = rf.FilterBar(bar, self.pg_engine, on_change=self.load_data)
        self.filter.pack(fill="x", padx=12, pady=8)

        self.board = BoardCanvas(self, bg="#F3F4F6", on_resize=self.render)
        self.board.grid(row=2, column=0, sticky="nsew", padx=6, pady=(0, 4))
        self.note_lbl = CTkLabel(self, text="", font=CTkFont(size=11), text_color="#6B7280", anchor="w")
        self.note_lbl.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 8))

        self.after(150, self.load_data)
        self._schedule_refresh()

    # ------------------------------------------------------------------ ตั้งเป้ารอบคอม
    def open_targets(self):
        cycles = cc.load_cycles(self.pg_engine)
        if not cycles:
            messagebox.showwarning("ตั้งเป้ารอบ", "ยังไม่มีตารางรอบคอมในฐานข้อมูล", parent=self)
            return
        win = CTkToplevel(self)
        win.title("เป้าบริษัทต่อรอบคอม")
        win.geometry("560x600")
        win.transient(self.winfo_toplevel())
        win.after(100, win.grab_set)
        CTkLabel(win, text="เป้าบริษัทต่อรอบ (ค่าสินค้าก่อน VAT) · เว้นว่าง = ยังไม่ตั้ง",
                 font=CTkFont(size=13, weight="bold")).pack(anchor="w", padx=16, pady=(14, 6))
        box = CTkScrollableFrame(win)
        box.pack(fill="both", expand=True, padx=12, pady=4)
        hol = pd.read_sql_query("SELECT holiday_date FROM company_holidays", self.pg_engine)
        holidays = [pd.Timestamp(x).date() for x in hol["holiday_date"]]
        for col, text in enumerate(("รอบ", "ช่วงวันที่", "วันทำงาน", "เป้า (บาท)")):
            CTkLabel(box, text=text, font=CTkFont(size=12, weight="bold")).grid(row=0, column=col, sticky="w", padx=6)
        entries = {}
        for i, c in enumerate(cycles, start=1):
            s, e = c["start_date"], c["end_date"]
            CTkLabel(box, text=c["name_th"] + ("  (ปิดแล้ว)" if c["is_locked"] else "")).grid(row=i, column=0, sticky="w", padx=6)
            CTkLabel(box, text=f"{s.day}/{s.month}/{s.year + 543} – {e.day}/{e.month}/{e.year + 543}").grid(row=i, column=1, sticky="w", padx=6)
            CTkLabel(box, text=str(len(working_days(s, e, holidays)))).grid(row=i, column=2, padx=6)
            if c["cycle_type"] == cc.SPECIAL:
                CTkLabel(box, text="ไม่มีเป้า").grid(row=i, column=3, sticky="w", padx=6, pady=2)
                continue
            ent = CTkEntry(box, width=130, justify="right")
            ent.grid(row=i, column=3, padx=6, pady=2)
            if c["company_target"] is not None:
                ent.insert(0, f"{c['company_target']:,.0f}")
            if c["is_locked"]:
                ent.configure(state="disabled")
            else:
                entries[c["cycle_key"]] = ent

        def save():
            values = {}
            for key, ent in entries.items():
                text = ent.get().replace(",", "").strip()
                try:
                    values[key] = float(text) if text else None
                    if values[key] is not None and values[key] < 0:
                        raise ValueError
                except ValueError:
                    messagebox.showwarning("ตั้งเป้ารอบ", f"เป้าของรอบ {key} ต้องเป็นตัวเลขไม่ติดลบ", parent=win)
                    return
            conn = self.app_container.get_connection()
            try:
                n = cc.save_targets(conn, values, getattr(self.app_container, "current_user_key", None))
            except Exception as ex:
                traceback.print_exc()
                messagebox.showerror("Error", f"บันทึกเป้าไม่สำเร็จ: {ex}", parent=win)
                return
            finally:
                self.app_container.release_connection(conn)
            messagebox.showinfo("ตั้งเป้ารอบ", f"บันทึกแล้ว {n} รอบ", parent=win)
            win.destroy()
            self.load_data()

        CTkButton(win, text="บันทึก", command=save).pack(pady=10)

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
            cycles = self.filter.cycles = cc.load_cycles(self.pg_engine)
            picked = self.filter.selected_cycle()            # โหมด "รอบคอม" = นับตามรอบในใบ SO
            # โหมดช่วงวันที่: ยอดรอบคอมยึดรอบที่ช่วงครอบวันมากที่สุด ; ไม่มีตารางรอบคอม = วิธีเดิม
            cyc = picked or cc.dominant_cycle(cycles, min(d1, rep), rep)
            start, end = (cyc["start_date"], cyc["end_date"]) if cyc else cycle_bounds(rep)
            self.cyc_start, self.cyc_end = start, end
            self.df, self._stale_hidden = load_scope(self.pg_engine, today)      # "ณ ตอนนี้" ไม่ขึ้นกับตัวกรอง
            self.board_df, _ = load_board(self.pg_engine, today)

            self.sold = sold_in_cycle(self.pg_engine, cyc, start, min(rep, end))       # สะสมรอบคอม
            if picked:
                self.period_text = "รอบคอม"
                self.today_df = self.sold
            else:
                self.today_df = sold_between(self.pg_engine, d1, rep)        # ยอด "ตามช่วง" (วันที่บิล)

            tg = pd.read_sql_query(_SQL_TARGETS, self.pg_engine)
            personal = tg["target"].sum()
            self.total_target, self.target_source = cc.target_for(cyc, personal)
            try:
                hol = pd.read_sql_query("SELECT holiday_date FROM company_holidays", self.pg_engine)
                holidays = [pd.Timestamp(x).date() for x in hol["holiday_date"]]
            except Exception:
                holidays = []
            self.work_days = working_days(start, end, holidays)
            self.filter.set_info(rf.range_info(cycles, d1, d2, holidays, personal))
            self.period_target = rf.range_info(cycles, d1, max(rep, d1), holidays, personal)["target"]

            rnd = cc.round_of(cyc)
            if rnd:                                                          # GM ใช้ชุด SO เดียวกับยอดสะสม
                gm = pd.read_sql_query(_SQL_GM.replace("c.bill_date::date BETWEEN %(d1)s AND %(d2)s", drs.ROUND_WHERE),
                                       self.pg_engine, params={"m": rnd[0], "y": rnd[1]})
            else:
                gm = pd.read_sql_query(_SQL_GM, self.pg_engine, params={"d1": start, "d2": min(rep, end)})
            try:
                cr = pd.read_sql_query(_SQL_COMM_RATE, self.pg_engine)
                self.comm_rate = commission_rate(zip(cr["sales"], cr["comm"]))
            except Exception:
                self.comm_rate = None
            try:
                ym = start.year * 12 + start.month - 1          # ใบจ่ายของรอบก่อนหน้า 1 เดือนเป็นต้นไป
                fl = pd.read_sql_query(_SQL_FROZEN, self.pg_engine, params={"ym": ym})
                frozen = frozen_from_logs(zip(fl["final_commission"], fl["detail_json"]))
            except Exception:
                traceback.print_exc()
                frozen = {}
            self.gm = blend_gm(zip(gm["so_number"], gm["status"], gm["goods"], gm["cost"]), rate=self.comm_rate, frozen=frozen)

            import so_overview
            director = pd.read_sql_query(
                "SELECT DISTINCT so_number FROM purchase_orders "
                "WHERE status = 'Pending Approval' AND approval_status = 'Pending Director'", self.pg_engine)
            info = so_overview.load_info(self.pg_engine, list(self.df["so_number"]))
            self.esc = escalations(self.df, info["bill_date"].to_dict(), list(director["so_number"]), today, holidays)
            types = so_overview.load_info(self.pg_engine, list(self.sold["so_number"]))["ptype"].to_dict()
            share = self.sold.groupby(self.sold["so_number"].map(types).fillna(so_overview.UNKNOWN))["goods"].sum()
            self.type_share = [(name, float(share[name])) for name in so_overview.TYPE_ORDER if name in share.index]

            c = pd.read_sql_query(_SQL_CASH, self.pg_engine, params={"d1": d1, "d2": rep})
            self.cash = {"p1": float(c["p1"].iloc[0] or 0), "p2": float(c["p2"].iloc[0] or 0), "n": int(c["n"].iloc[0] or 0)}
            self.cycle_lbl.configure(text=f"{start.day} {_TH[start.month]} – {end.day} {_TH[end.month]} {end.year + 543}")
            self.render()
        except Exception as e:
            traceback.print_exc()
            if not silent:
                messagebox.showerror("Error", f"ดึงข้อมูลภาพรวมผู้บริหารไม่สำเร็จ: {e}", parent=self)

    # ---------------------------------------------------------------- render
    def render(self):
        bc = self.board
        S = bc.S
        bc.clear()
        W = bc.width
        M, G = S(10), S(10)
        rep = self._report_date()
        y = M
        y = self._draw_kpis(M, y, W - 2 * M, G) + G
        y = self._draw_gm(M, y, W - 2 * M) + G
        left_w = (W - 2 * M - G) * 0.64
        right_w = (W - 2 * M - G) - left_w
        rx = M + left_w + G
        yl = self._draw_todo(M, y, left_w)
        yr = self._draw_status(rx, y, right_w)
        yr = self._draw_concentration(rx, yr + G, right_w)
        yr = self._draw_types(rx, yr + G, right_w)
        y = max(yl, yr) + G
        yl = self._draw_chart(M, y, left_w, rep)
        yr = self._draw_by_sale(rx, y, right_w)
        y = max(yl, yr)
        bc.set_height(y + M)
        tgt = (f"{self.target_source} {self.total_target / 1e6:.2f} ล้าน" if self.total_target
               else self.target_source if self.target_source.startswith("ช่วงพิเศษ") else "ยังไม่ได้ตั้งเป้า")
        txt = (f"รายงาน ณ {rep.day:02d}/{rep.month:02d}/{rep.year + 543} · {tgt} · วันทำงานในรอบ {len(self.work_days)} วัน "
               f"(จันทร์–เสาร์ ไม่รวมวันหยุดบริษัท)")
        if self._stale_hidden:
            txt += f"  |  ไม่แสดงงานเปิดที่เลยกำหนดเกิน {drs.STALE_DAYS} วัน {self._stale_hidden} รายการ"
        self.note_lbl.configure(text=txt)

    def _card(self, x, y, w, h, fill="white", outline="#E5E7EB"):
        return self.board.rrect(x, y, x + w, y + h, r=self.board.S(12), fill=fill, outline=outline)

    # ---- 6 การ์ด KPI ----
    def _draw_kpis(self, x, y, w, gap):
        bc = self.board
        S = bc.S
        rep = self._report_date()
        df = self.df
        n_cards = 6
        cw = (w - gap * (n_cards - 1)) / n_cards
        ch = S(132)

        today_amt, today_n = float(self.today_df["goods"].sum()), len(self.today_df)
        mtd = float(self.sold["goods"].sum())
        status = rf.round_status(self.sold)
        dt = self.period_target
        exp = expected_to_date(self.total_target, self.work_days, rep)
        done_days = sum(1 for d in self.work_days if d <= rep)
        period = self.period_text
        owe = df[df["outstanding"] > drs.TOL] if len(df) else df
        n_part = int(((owe["paid"] > 0.005)).sum()) if len(owe) else 0
        n_unpaid = int(((owe["paid"] <= 0.005)).sum()) if len(owe) else 0
        wait = self.board_df[self.board_df["col"] == "wait"] if len(self.board_df) else self.board_df
        reasons = df["reasons"] if len(df) else pd.Series([], dtype=object)
        n_dl04 = int(reasons.apply(lambda rs: any(c == "DL-04" for c, _ in rs)).sum()) if len(df) else 0
        n_dl03 = int(reasons.apply(lambda rs: any(c == "DL-03" for c, _ in rs)).sum()) if len(df) else 0
        cash = self.cash["p1"] + self.cash["p2"]

        cards = [
            dict(title=f"ยอดขาย{period} (ก่อน VAT)", big=_fmt(today_amt, 0), color="#111827",
                 bar=(today_amt / dt if dt else None, "#1D4ED8", None),
                 sub=(f"{today_n} SO · {today_amt / dt * 100:.0f}% ของเป้าช่วง ≈ {dt:,.0f}" if dt else f"{today_n} SO · ช่วงนี้ไม่มีเป้า")),
            dict(title="ยอดรอบคอม" + ("" if status["final"] else " · ยังไม่สรุป"), big=_fmt(mtd, 0), color="#111827",
                 bar=(mtd / self.total_target if self.total_target else None, "#16A34A" if (self.total_target and mtd >= exp) else "#1D4ED8",
                      (exp / self.total_target) if self.total_target else None),
                 sub=((f"เป้า {self.total_target / 1e6:.2f} ล้าน · ควรได้ ≈ {exp / 1e6:.2f} ล้าน"
                       if self.total_target else "ยังไม่ได้ตั้งเป้า")
                      + f"\nHR ตรวจแล้ว {status['checked'] / 1e6:.2f} · รอตรวจ {status['pending'] / 1e6:.2f} ล้าน")),
            dict(title=f"เงินรับ{period} (รวม VAT)", big=_fmt(cash, 0), color="#166534", bar=None,
                 sub=f"{self.cash['n']} SO · งวดแรก {self.cash['p1']:,.0f} · งวดหลัง {self.cash['p2']:,.0f}"),
            dict(title="ค้างชำระ · ณ ตอนนี้", big=_fmt(float(owe["outstanding"].sum()) if len(owe) else 0.0, 0), color="#B45309", bar=None,
                 sub=f"{len(owe)} SO · มัดจำแล้ว {n_part} · ยังไม่ชำระ {n_unpaid}"),
            dict(title="รอจัดซื้อรับงาน · ณ ตอนนี้", big=f"{len(wait)} ใบ", color="#B45309", bar=None,
                 sub=f"มูลค่า {float(wait['sales_service_amount'].sum()) if len(wait) else 0:,.0f}"),
            dict(title="เสี่ยงส่งไม่ทัน · ณ ตอนนี้", big=f"{n_dl04 + n_dl03} ใบ", color="#B91C1C", bar=None,
                 alert=(n_dl04 + n_dl03) > 0, sub=f"ส่งภายใน D-1 ยังไม่มี PO {n_dl04} · เลยกำหนด {n_dl03}"),
        ]
        for i, c in enumerate(cards):
            cx = x + i * (cw + gap)
            alert = c.get("alert", False)
            self._card(cx, y, cw, ch, fill="#FEE2E2" if alert else "white", outline="#FCA5A5" if alert else "#E5E7EB")
            bc.text(cx + S(14), y + S(10), c["title"], size=9, fill="#B91C1C" if alert else "#6B7280")
            bc.text(cx + S(14), y + S(28), c["big"], size=19, bold=True, fill=c["color"])
            if c["bar"] is not None and c["bar"][0] is not None:
                pct, color, marker = c["bar"]
                bx, bw = cx + S(14), cw - S(28)
                bc.bar(bx, y + S(66), bw, S(7), pct, color=color)
                if marker is not None:
                    mx = bx + bw * max(0.0, min(marker, 1.0))
                    bc.line(mx, y + S(62), mx, y + S(77), fill="#111827", width=2)
            bc.text(cx + S(14), y + S(82), c["sub"], size=8, fill="#B91C1C" if alert else "#6B7280", width=cw - S(28))
        return y + ch

    # ---- Gross Margin คาดการณ์ (หลังหักค่าคอม) ----
    def _draw_gm(self, x, y, w):
        bc = self.board
        S = bc.S
        g = self.gm
        h = S(138)
        self._card(x, y, w, h)
        bc.text(x + S(16), y + S(12), "Gross Margin คาดการณ์ (รอบนี้)", size=13, bold=True)
        if g["before"] is None:
            bc.text(x + S(16), y + S(48), "ยังไม่มี SO ที่เปิด PO ครบในรอบนี้ จึงยังประมาณ margin ไม่ได้", size=10, fill="#9CA3AF")
            return y + h
        main = g["after"] if g["after"] is not None else g["before"]
        label = "หลังหักค่าคอม" if g["after"] is not None else "ก่อนหักค่าคอม"
        bc.text(x + S(16), y + S(40), f"{main * 100:.1f}%", size=26, bold=True, fill="#1D4ED8")
        bc.text(x + S(16), y + S(84), f"{label} · กำไร ≈ {(g['gp_after'] if g['after'] is not None else g['gp_before']):,.0f} บาท จากยอดขาย {g['sales_total']:,.0f}",
                size=9, fill="#6B7280")
        mx = x + w * 0.42
        bc.text(mx, y + S(44), "ก่อนหักค่าคอม", size=9, fill="#6B7280")
        bc.text(mx, y + S(60), f"{g['before'] * 100:.1f}%", size=16, bold=True, fill="#111827")
        bx = x + w * 0.62
        bw = w * 0.34
        bc.text(bx, y + S(44), "ตัวเลขนี้เชื่อถือได้แค่ไหน (สัดส่วนยอดขาย)", size=9, fill="#6B7280")
        lock = g["locked_share"]
        conf = max(g["coverage"] - g["locked_share"], 0.0)
        est = max(1.0 - lock - conf, 0.0)
        parts = [(lock, "#166534", "นิ่งแล้ว (จ่ายค่าคอมแล้ว)"), (conf, "#86B99A", "ต้นทุนจริงแล้ว ยังไม่จ่ายคอม"),
                 (est, "#F0B25B", "ประมาณการ (ยังไม่เปิด PO ครบ)")]
        by, bh = y + S(64), S(12)
        bc.rrect(bx, by, bx + bw, by + bh, r=bh / 2, fill="#E5E7EB")
        acc = 0.0
        for k, (share, color, _t) in enumerate(parts):
            if share <= 0:
                continue
            x1, x2 = bx + bw * acc, bx + bw * (acc + share)
            bc.rect(x1, by, x2, by + bh, fill=color)
            acc += share
        ly = y + S(84)
        for share, color, label in parts:
            bc.text(bx, ly, "■", size=9, fill=color)
            bc.text(bx + S(16), ly, label, size=9)
            bc.text(bx + bw, ly, f"{share * 100:.0f}%", size=9, bold=True, anchor="ne")
            ly += S(16)
        return y + h

    # ---- ต้องให้ผู้บริหารเห็น ----
    def _open_team(self, team, level):
        """level 0 = ด่วน, 1 = เฝ้าระวัง — ดึงข้อมูลล่าสุดก่อน ให้ตัวเลขบนหน้ากับรายการตรงกัน"""
        self.load_data(silent=True)
        rows = team_counts(self.df)[team][level]
        title = f"{team} · {('ด่วน', 'เฝ้าระวัง')[level]}"
        if not rows:
            messagebox.showinfo(title, "ตอนนี้ไม่มีรายการแล้ว (อัปเดตตัวเลขบนหน้าจอให้แล้ว)", parent=self)
            return
        self._open_list(title, rows)

    def _open_list(self, title, so_numbers):
        import so_overview
        if not so_numbers:
            return
        rows = so_overview.load_rows(self.pg_engine, so_numbers, date.today())
        so_overview.SOTableWindow(self, self.app_container, open_df=rows, title=title)

    def _open_detail(self, so_number):
        import so_overview
        so_overview.SODetailWindow(self, self.app_container, so_number, on_change=getattr(self, "load_data", None))

    def _draw_todo(self, x, y, w):
        bc = self.board
        S = bc.S
        bg = self._card(x, y, w, 10)
        bc.text(x + S(16), y + S(14), "ต้องให้ผู้บริหารเห็น", size=14, bold=True)
        bc.text(x + w - S(16), y + S(18), "คลิกตัวเลขเพื่อดูรายการ", size=9, fill="#6B7280", anchor="ne")
        cy = y + S(48)
        # ตัวเลขด่วน/เฝ้าระวัง แยกฝ่าย
        half = (w - S(32) - S(10)) / 2
        for i, (team, (urgent, watch)) in enumerate(team_counts(self.df).items()):
            bx = x + S(16) + i * (half + S(10))
            bc.rrect(bx, cy, bx + half, cy + S(48), r=S(10), fill="#F9FAFB", outline="#E5E7EB")
            bc.text(bx + S(12), cy + S(14), team, size=11, bold=True)
            right = bx + half - S(10)
            for k, (level, label, rows, style) in enumerate(((1, "เฝ้าระวัง", watch, LEVEL_STYLE["watch"]),
                                                             (0, "ด่วน", urgent, LEVEL_STYLE["urgent"]))):
                tag = f"team_{i}_{k}"
                wd, _h = bc.badge(right, cy + S(13), f"{label} {len(rows)}", style[1], style[2], size=10, anchor="ne",
                                  padx=10, pady=3, tags=(tag,))
                bc.tag_click(tag, lambda t=team, lv=level: self.after_idle(self._open_team, t, lv))   # หลังจบ event: หน้าจอวาดใหม่
                right -= wd + S(8)
        cy += S(62)
        _, bb = bc.text(x + S(16), cy, f"ถูกยกระดับ {len(self.esc)} ใบ", size=11, bold=True)
        bc.text(x + w - S(16), cy + S(2),
                f"ด่วนติดต่อกันเกิน 1 วัน · ดีล ≥ {ESC_DEAL_MIN:,.0f} ที่มีความเสี่ยง · รอผู้บริหารอนุมัติ",
                size=9, fill="#6B7280", anchor="ne")
        cy = bb[3] + S(8)
        bc.line(x + S(16), cy - S(4), x + w - S(16), cy - S(4))
        if not self.esc:
            bc.text(x + w / 2, cy + S(8), "ไม่มีรายการที่ถูกยกระดับ", size=10, fill="#9CA3AF", anchor="n")
            cy += S(40)
        lookup = self.df.set_index("so_number") if len(self.df) else self.df
        for i, (so, why) in enumerate(self.esc[:TODO_ROWS]):
            top = cy
            _, bb = bc.text(x + S(16), top + S(6), so, size=10, bold=True)
            r = lookup.loc[so] if so in lookup.index else None
            name = (clean_text(r["customer_name"]) or "-") if r is not None else "-"
            _, bb2 = bc.text(x + S(16), bb[3], name, size=8, fill="#6B7280", width=w * 0.3)
            _, bb3 = bc.text(x + w * 0.37, top + S(8), " · ".join(why), size=9, fill="#B91C1C", width=w * 0.34)
            who = f"{r['pu'] or UNASSIGNED} · {r['sale_key'] or '-'}" if r is not None else ""
            bc.text(x + w - S(86), top + S(10), who, size=9, fill="#6B7280", anchor="ne")
            tag = f"esc_{i}"
            bc.badge(x + w - S(16), top + S(8), "เปิดดู", "#EEF2FF", "#1E3A8A", size=9, anchor="ne", padx=10, pady=3, tags=(tag,))
            bc.tag_click(tag, lambda s=so: self._open_detail(s))
            cy = max(bb2[3], bb3[3], top + S(40)) + S(8)
            bc.line(x + S(16), cy - S(2), x + w - S(16), cy - S(2), fill="#F3F4F6")
        if len(self.esc) > TODO_ROWS:
            tag = "esc_all"
            bc.text(x + S(16), cy + S(4), f"และอีก {len(self.esc) - TODO_ROWS} รายการ — คลิกดูทั้งหมด", size=9,
                    fill="#1D4ED8", tags=(tag,))
            bc.tag_click(tag, lambda: self._open_list("รายการที่ถูกยกระดับ", [s for s, _ in self.esc]))
            cy += S(24)
        bottom = cy + S(10)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---- สัดส่วนประเภทงาน (Stock/Trade) ----
    def _draw_types(self, x, y, w):
        from so_overview import TYPE_STYLE
        bc = self.board
        S = bc.S
        bg = self._card(x, y, w, 10)
        bc.text(x + S(16), y + S(14), "สัดส่วน Stock / Trade (รอบคอมนี้)", size=13, bold=True)
        cy = y + S(48)
        total = sum(v for _, v in self.type_share)
        if total <= 0:
            bc.text(x + w / 2, cy, "ยังไม่มียอดขายในรอบนี้", size=10, fill="#9CA3AF", anchor="n")
            bottom = cy + S(40)
        else:
            for name, value in self.type_share:
                bc.text(x + S(16), cy, name, size=10, bold=True)
                bc.text(x + w - S(16), cy, f"{value:,.0f} · {value / total * 100:.1f}%", size=10, anchor="ne")
                cy += S(22)
                bc.bar(x + S(16), cy, w - S(32), S(8), value / total, color=TYPE_STYLE[name][1])
                cy += S(18)
            _, bb = bc.text(x + S(16), cy + S(2), "แบ่งตามประเภทงานของ SO (ดูจากรหัสคลังใน PO) · ยอดค่าสินค้าก่อน VAT",
                            size=8, fill="#6B7280", width=w - S(32))
            bottom = bb[3] + S(10)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---- สถานะงานจัดซื้อ ----
    def _draw_status(self, x, y, w):
        bc = self.board
        S = bc.S
        df = self.df
        bg = self._card(x, y, w, 10)
        bc.text(x + S(16), y + S(14), f"สถานะงานจัดซื้อ ({len(self.board_df)} SO)", size=13, bold=True)
        cy = y + S(48)
        bd = self.board_df
        counts = [int((bd["col"] == k).sum()) if len(bd) else 0 for k, _t, _c in COLS]
        tot = sum(counts)
        bx, bw, bh = x + S(16), w - S(32), S(26)
        if tot:
            acc = 0.0
            for (key, label, color), c in zip(COLS, counts):
                if c:
                    seg = bw * c / tot
                    bc.rect(bx + acc, cy, bx + acc + seg, cy + bh, fill=color)
                    acc += seg
        else:
            bc.rect(bx, cy, bx + bw, cy + bh, fill="#E5E7EB")
        cy += bh + S(16)
        for (key, label, color), c in zip(COLS, counts):
            bc.text(bx, cy, "■", size=10, fill=color)
            bc.text(bx + S(18), cy, label, size=10)
            bc.text(bx + bw, cy, str(c), size=10, bold=True, anchor="ne")
            cy += S(24)
        bottom = cy + S(8)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---- การกระจุกตัวของยอด ----
    def _draw_concentration(self, x, y, w):
        bc = self.board
        S = bc.S
        t = self.today_df
        bg = self._card(x, y, w, 10)
        bc.text(x + S(16), y + S(14), "การกระจุกตัวของยอด", size=13, bold=True)
        share, rest, total = concentration(t["goods"] if len(t) else [], 3)
        cy = y + S(50)
        if total <= 0:
            bc.text(x + w / 2, cy, f"{self.period_text}ยังไม่มียอดขาย", size=10, fill="#9CA3AF", anchor="n")
            bottom = cy + S(40)
        else:
            bc.text(x + S(16), cy, f"{share * 100:.1f}%", size=22, bold=True, fill="#B45309")
            cy += S(44)
            bc.text(x + S(16), cy, f"ของยอด{self.period_text}มาจาก {min(3, len(t))} SO ใหญ่สุด", size=9, fill="#6B7280")
            cy += S(24)
            for r in t.sort_values("goods", ascending=False).head(3).itertuples():
                bc.text(x + S(16), cy, f"{r.so_number} · {r.sale_key or '-'}", size=9)
                bc.text(x + w - S(16), cy, f"{r.goods:,.0f}", size=9, anchor="ne")
                cy += S(22)
            bc.line(x + S(16), cy, x + w - S(16), cy)
            bc.text(x + S(16), cy + S(8), f"ไม่รวม {max(len(t) - 3, 0)} ใบ ยอด{self.period_text} = {rest:,.0f}", size=9, fill="#6B7280")
            bottom = cy + S(36)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---- ยอดขายรายวันตลอดรอบ ----
    def _draw_chart(self, x, y, w, rep):
        bc = self.board
        S = bc.S
        start, end = self.cyc_start, self.cyc_end
        bg = self._card(x, y, w, 10)
        bc.text(x + S(16), y + S(14), f"ยอดขายรายวัน · รอบ {start.day} {_TH[start.month]} – {end.day} {_TH[end.month]}", size=13, bold=True)
        bc.text(x + w - S(16), y + S(18), "SO ของรอบ วางตามวันที่บิล (บิลนอกช่วงไม่แสดงในกราฟ) · เส้นประ = เป้าวัน · น้ำเงิน = วันที่รายงาน", size=8,
                fill="#6B7280", anchor="ne")
        days = []
        d = start
        while d <= end:
            days.append(d)
            d += timedelta(days=1)
        by_day = self.sold.groupby("rec_date")["goods"].sum().to_dict() if len(self.sold) else {}
        dt = daily_target(self.total_target, self.work_days)
        top_v = max([float(v) for v in by_day.values()] + [dt, 1.0]) * 1.12
        px, pw = x + S(24), w - S(48)
        py, ph = y + S(56), S(150)
        slot = pw / len(days)
        bar_w = max(slot * 0.68, 2)
        for i, day in enumerate(days):
            bx = px + i * slot + (slot - bar_w) / 2
            v = float(by_day.get(day, 0.0))
            if day <= rep:
                hbar = ph * v / top_v
                color = "#1D4ED8" if day == rep else "#D1D5DB"
                if hbar > 0:
                    bc.rect(bx, py + ph - hbar, bx + bar_w, py + ph, fill=color)
                else:
                    bc.rect(bx, py + ph - S(3), bx + bar_w, py + ph, fill="#E5E7EB")
            bc.text(px + i * slot + slot / 2, py + ph + S(6), str(day.day), size=8,
                    fill="#111827" if day == rep else "#6B7280", bold=(day == rep), anchor="n")
        bc.line(px, py + ph, px + pw, py + ph, fill="#CBD5E1")
        if dt > 0:
            ty = py + ph - ph * dt / top_v
            bc.canvas.create_line(px, ty, px + pw, ty, fill="#B45309", width=2, dash=(5, 3))
            bc.text(px + pw, ty - S(4), f"เป้าวัน {dt:,.0f}", size=8, fill="#B45309", anchor="se")
        bottom = py + ph + S(34)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---- ยอดขายรายเซลส์วันนี้ ----
    def _draw_by_sale(self, x, y, w):
        bc = self.board
        S = bc.S
        bg = self._card(x, y, w, 10)
        bc.text(x + S(16), y + S(14), f"ยอดขายรายเซลส์{self.period_text}", size=13, bold=True)
        cy = y + S(50)
        t = self.today_df
        if t.empty:
            bc.text(x + w / 2, cy, f"{self.period_text}ยังไม่มียอดขาย", size=10, fill="#9CA3AF", anchor="n")
            bottom = cy + S(40)
        else:
            g = t.groupby(t["sale_key"].map(sale_group))["goods"].sum().sort_values(ascending=False)
            total, mx = float(g.sum()), float(g.max())
            for sale, amt in g.items():
                bc.text(x + S(16), cy, str(sale), size=10, bold=True)
                bc.text(x + w - S(16), cy, f"{amt:,.0f} · {amt / total * 100:.1f}%", size=10, anchor="ne")
                cy += S(22)
                bc.bar(x + S(16), cy, w - S(32), S(8), amt / mx, color="#1D4ED8")
                cy += S(22)
            bottom = cy + S(4)
        bc.set_rrect(bg, x, y, x + w, bottom, r=S(12))
        return bottom

    # ---------------------------------------------------------------- export
    def export_excel(self):
        if self.df is None or self.df.empty:
            messagebox.showinfo("ไม่มีข้อมูล", "ไม่มีข้อมูลให้ Export", parent=self)
            return
        rep = self._report_date()
        start, end = self.cyc_start, self.cyc_end
        d1, d2 = self.filter.get_range()
        dt = self.period_target
        exp = expected_to_date(self.total_target, self.work_days, rep)
        kpi = pd.DataFrame([
            ("วันที่รายงาน", f"{rep.day:02d}/{rep.month:02d}/{rep.year + 543}"),
            ("รอบ", f"{start.strftime('%d/%m/%Y')} – {end.strftime('%d/%m/%Y')}"),
            ("ช่วงที่เลือก", f"{_thai_date(d1)} – {_thai_date(d2)}"),
            (f"ยอดขาย{self.period_text} (ก่อน VAT)", float(self.today_df["goods"].sum())),
            ("เป้าของช่วง (ถึงวันรายงาน)", dt),
            ("ยอดรอบคอม (ตามรอบในใบ SO)", float(self.sold["goods"].sum())),
            ("สถานะยอดรอบคอม", rf.status_text(rf.round_status(self.sold))),
            ("เป้ารวม", self.total_target),
            ("ยอดที่ควรได้ถึงวันนี้ (ตามวันทำงาน)", exp),
            (f"เงินรับ{self.period_text} (รวม VAT)", self.cash["p1"] + self.cash["p2"]),
            ("ค้างชำระ (งานในรายการ)", float(self.df["outstanding"].sum())),
            ("GM ก่อนคอม (forecast)", self.gm["before"]),
            ("GM หลังคอม (forecast)", self.gm["after"]),
            ("อัตราค่าคอมประมาณ (3 รอบล่าสุด)", self.comm_rate),
            ("สัดส่วนยอดที่นิ่งแล้ว (จ่ายคอมแล้ว)", self.gm["locked_share"]),
            ("สัดส่วนยอดที่มีต้นทุนจริงแล้ว", self.gm["coverage"]),
        ], columns=["รายการ", "ค่า"])
        lvname = {"urgent": "ด่วน", "watch": "เฝ้าระวัง", "normal": "ปกติ"}
        todo = self.df[self.df["level"].isin(["urgent", "watch"])]
        todo_out = pd.DataFrame({
            "เลขที่ SO": todo["so_number"], "ระดับ": todo["level"].map(lvname),
            "เหตุ": todo["reasons"].apply(lambda rs: " | ".join(f"{c} {t}" for c, t in rs)),
            "ลูกค้า": todo["customer_name"].apply(clean_text), "เซลส์": todo["sale_key"],
            "ผู้รับงาน (PU)": todo["pu"].fillna(UNASSIGNED), "ยอดสินค้า": todo["goods"],
            "วันส่ง": todo["delivery"].apply(lambda d: f"{d.day:02d}/{d.month:02d}/{d.year + 543}"),
            "D-x": todo["n"].apply(lambda n: _d_label(int(n))),
        })
        daily = self.sold.groupby("rec_date")["goods"].sum().reset_index().rename(columns={"rec_date": "วันที่", "goods": "ยอดจอง"})
        period = self.today_df.assign(sale_key=self.today_df["sale_key"].map(sale_group))
        in_round = self.sold.assign(sale_key=self.sold["sale_key"].map(sale_group))
        by_sale = (pd.DataFrame({f"ยอด{self.period_text}": period.groupby("sale_key")["goods"].sum(),
                                 "ยอดสะสมรอบเดือน": in_round.groupby("sale_key")["goods"].sum(),
                                 "จำนวน SO ในรอบ": in_round.groupby("sale_key")["so_number"].count()})
                   .fillna(0).rename_axis("เซลส์").reset_index().sort_values("ยอดสะสมรอบเดือน", ascending=False))
        # รายใบที่ประกอบเป็นตัวเลขบนการ์ด (ยอดรวมของชีตต้องเท่ากับการ์ด)
        sold_out = so_detail_sheet(self.sold)
        owe = self.df[self.df["outstanding"] > drs.TOL].sort_values("outstanding", ascending=False)
        owe_out = pd.DataFrame({
            "เลขที่ SO": owe["so_number"], "ลูกค้า": owe["customer_name"].apply(clean_text), "เซลส์": owe["sale_key"],
            "ต้องชำระ (รวม VAT)": owe["required"], "ชำระแล้ว": owe["paid"], "ค้างชำระ": owe["outstanding"],
            "วันส่ง": owe["delivery"].apply(lambda d: f"{d.day:02d}/{d.month:02d}/{d.year + 543}"),
        })
        wait = self.board_df[self.board_df["col"] == "wait"]
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
                                            initialfile=f"ภาพรวมผู้บริหาร_{rep.strftime('%Y%m%d')}.xlsx", parent=self)
        if path:
            try:
                with pd.ExcelWriter(path, engine="openpyxl") as xw:
                    kpi.to_excel(xw, index=False, sheet_name="สรุป")
                    rf.summary_table(self.sold, self.today_df, "สะสมรอบคอม", self.period_text).to_excel(
                        xw, index=False, sheet_name="สรุปยอดแบบ Excel")
                    pd.DataFrame([(so, " | ".join(why)) for so, why in self.esc], columns=["เลขที่ SO", "เหตุที่ยกระดับ"]
                                 ).to_excel(xw, index=False, sheet_name="ยกระดับถึงผู้บริหาร")
                    todo_out.to_excel(xw, index=False, sheet_name="ต้องทำวันนี้")
                    pd.DataFrame(self.type_share, columns=["ประเภทงาน", "ยอดค่าสินค้า (ก่อน VAT)"]).to_excel(
                        xw, index=False, sheet_name="Stock-Trade")
                    daily.to_excel(xw, index=False, sheet_name="ยอดรายวัน")
                    by_sale.to_excel(xw, index=False, sheet_name="รายเซลส์")
                    sold_out.to_excel(xw, index=False, sheet_name="SO ในรอบ (MTD)")
                    owe_out.to_excel(xw, index=False, sheet_name="ค้างชำระ")
                    so_detail_wait(wait).to_excel(xw, index=False, sheet_name="รอจัดซื้อรับงาน")
                    for ws in xw.sheets.values():
                        _format_sheet(ws)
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
                self.filter.roll_over()
                self.load_data(silent=True)
            self._schedule_refresh()
        except Exception:
            pass


_TH = {1: "ม.ค.", 2: "ก.พ.", 3: "มี.ค.", 4: "เม.ย.", 5: "พ.ค.", 6: "มิ.ย.", 7: "ก.ค.", 8: "ส.ค.", 9: "ก.ย.", 10: "ต.ค.", 11: "พ.ย.", 12: "ธ.ค."}
