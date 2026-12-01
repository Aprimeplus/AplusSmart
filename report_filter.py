"""ตัวกรองวันที่ร่วมของหน้ารายงาน + สรุปยอดแบบ Excel (DEV-SPEC-RISK-6911-001 หัวข้อ 4 และ 5.2)

ฟังก์ชันคำนวณเป็นฟังก์ชันล้วน (มีเทสต์ใน test_report_filter.py) ; FilterBar คือแถบตัวกรองบนหน้าจอ
"""
from datetime import date, datetime, timedelta

import pandas as pd
from customtkinter import CTkFrame, CTkLabel, CTkButton, CTkFont, CTkOptionMenu, CTkSegmentedButton

import commission_cycle as cc
from custom_widgets import DateSelector
from post_verify_alerts import NON_COMMISSION_SALE_KEYS

VAT = 1.07
WORK_WEEKDAYS = (0, 1, 2, 3, 4, 5)                # จันทร์–เสาร์
MODE_RANGE, MODE_CYCLE = "ช่วงวันที่", "รอบคอม"
QUICK = (("today", "วันนี้"), ("yesterday", "เมื่อวาน"), ("last7", "7 วันล่าสุด"),
         ("mtd", "เดือนนี้ถึงวันนี้"), ("prev_month", "เดือนก่อน"))


def quick_range(key, today):
    if key == "today":
        return today, today
    if key == "yesterday":
        d = today - timedelta(days=1)
        return d, d
    if key == "last7":
        return today - timedelta(days=6), today
    if key == "mtd":
        return today.replace(day=1), today
    if key == "prev_month":
        last = today.replace(day=1) - timedelta(days=1)
        return last.replace(day=1), last
    raise ValueError(key)


def _days(start, end):
    d = start
    while d <= end:
        yield d
        d += timedelta(days=1)


def _is_work(d, holidays):
    return d.weekday() in WORK_WEEKDAYS and d not in holidays


def range_info(cycles, d1, d2, holidays, personal_total):
    """เป้าของช่วง = ผลรวมเป้าวันของแต่ละวันทำงานในช่วง (เป้าวัน = เป้าของรอบ ÷ วันทำงานของรอบ)
    คืน dict: work_days, target, source, crosses_special"""
    holidays = set(holidays)
    cache, target, n, sources, special = {}, 0.0, 0, [], False
    for d in _days(d1, d2):
        cyc = cc.find_cycle(cycles, d)
        if cyc and cyc["cycle_type"] == cc.SPECIAL:
            special = True
        if not _is_work(d, holidays):
            continue
        n += 1
        if cyc is None:
            continue
        key = cyc["cycle_key"]
        if key not in cache:
            total, src = cc.target_for(cyc, personal_total)
            wd = sum(1 for x in _days(cyc["start_date"], cyc["end_date"]) if _is_work(x, holidays))
            cache[key] = (total / wd if wd else 0.0, src)
        target += cache[key][0]
        if cache[key][1] not in sources:
            sources.append(cache[key][1])
    return dict(work_days=n, target=target, source=" + ".join(sources) or "ไม่มีเป้า", crosses_special=special,
                spans=[(c["name_th"], days) for c, days in cc.spanned(cycles, d1, d2)])


SUMMARY_COLUMNS = ["ยอดขายสินค้า (ไม่รวม VAT)", "ค่าส่ง/ตัด/เจาะ (ไม่รวม VAT)", "รวมทั้งบิล (รวม VAT)", "จำนวนบิล",
                   "เฉลี่ย/บิล (ไม่รวม VAT)", "ชำระแล้ว (รวม VAT)", "ค้างชำระ (รวม VAT)"]


def summary_values(sold):
    """7 ค่าของแถวสรุป จากตาราง SO (คอลัมน์ goods, service, ship, paid, diff) — diff ติดลบ = ยังค้างชำระ"""
    if sold is None or len(sold) == 0:
        return [0.0, 0.0, 0.0, 0, 0.0, 0.0, 0.0]
    num = lambda c: pd.to_numeric(sold[c], errors="coerce").fillna(0.0)
    goods, other = float(num("goods").sum()), float(num("service").sum() + num("ship").sum())
    n = len(sold)
    return [goods, other, round((goods + other) * VAT, 2), n, goods / n,
            float(num("paid").sum()), float((-num("diff")).clip(lower=0).sum())]


def summary_table(acc, period, acc_label, period_label):
    return pd.DataFrame([[acc_label] + summary_values(acc), [period_label] + summary_values(period)],
                        columns=["แถว"] + SUMMARY_COLUMNS)


def cycle_choices(cycles):
    """{ปี พ.ศ.: {ชื่อเดือน: รอบ}} สำหรับช่องเลือกแยกปี/เดือน (ชื่อรอบลงท้ายด้วยปี) เรียงตามวันที่"""
    out = {}
    for c in cycles:
        month, year = c["name_th"].rsplit(" ", 1)
        out.setdefault(year, {})[month] = c
    return out


def round_status(sold):
    """สถานะยอดของรอบ: final = จ่ายค่าคอมครบทุกใบแล้ว ; checked = HR ตรวจแล้ว (รวมจ่ายแล้ว) ; pending = รอตรวจ
    company = งานของบริษัท (Sale Center) ที่ไม่มีค่าคอม — อยู่ในยอดรวมแต่ไม่นับว่า "รอตรวจ" """
    if sold is None or len(sold) == 0:
        return dict(final=False, checked=0.0, pending=0.0, company=0.0)
    goods = pd.to_numeric(sold["goods"], errors="coerce").fillna(0.0)
    is_company = (sold["sale_key"].isin(NON_COMMISSION_SALE_KEYS) if "sale_key" in sold.columns
                  else pd.Series(False, index=sold.index))
    done = sold["status"].isin(["HR Verified", "Paid"])
    paid = (sold["status"] == "Paid") | sold["payout_id"].notna()
    return dict(final=bool((~is_company).any() and paid[~is_company].all()),
                checked=float(goods[done & ~is_company].sum()), pending=float(goods[~done & ~is_company].sum()),
                company=float(goods[is_company].sum()))


def status_text(st):
    head = "จ่ายค่าคอมครบแล้ว" if st["final"] else "ยังไม่สรุป"
    text = f"{head} · HR ตรวจแล้ว {st['checked']:,.0f} · รอตรวจ {st['pending']:,.0f}"
    return text + (f" · งานบริษัท (ไม่คิดคอม) {st['company']:,.0f}" if st.get("company") else "")


def th_date(d):
    return f"{d.day:02d}/{d.month:02d}/{d.year + 543}"


def period_label(d1, d2, today=None):
    today = today or date.today()
    if d1 == d2:
        return "วันนี้" if d1 == today else f"วันที่ {d1.day:02d}/{d1.month:02d}"   # สั้นพอสำหรับหัวการ์ด
    return "ช่วงที่เลือก"


class FilterBar(CTkFrame):
    """แถบตัวกรอง: [ช่วงวันที่] จาก–ถึง + ปุ่มด่วน หรือ [รอบคอม] ; เรียก on_change() เมื่อเปลี่ยน"""

    def __init__(self, master, engine, on_change, **kwargs):
        super().__init__(master, fg_color="transparent", **kwargs)
        self.on_change = on_change
        self.cycles = cc.load_cycles(engine)
        self.quick = "today"                       # None = ผู้ใช้เลือกวันเอง
        today = date.today()
        self.d1 = self.d2 = today
        self._today = today

        row = CTkFrame(self, fg_color="transparent")
        row.pack(fill="x")
        self.mode = CTkSegmentedButton(row, values=[MODE_RANGE, MODE_CYCLE], command=self._on_mode)
        self.mode.set(MODE_RANGE)
        self.mode.pack(side="left", padx=(0, 10))

        self.range_box = CTkFrame(row, fg_color="transparent")
        CTkLabel(self.range_box, text="จาก", text_color="#6B7280").pack(side="left")
        self.from_sel = DateSelector(self.range_box)
        self.from_sel.pack(side="left", padx=4)
        CTkLabel(self.range_box, text="ถึง", text_color="#6B7280").pack(side="left")
        self.to_sel = DateSelector(self.range_box)
        self.to_sel.pack(side="left", padx=4)
        CTkButton(self.range_box, text="ดูข้อมูล", width=70, command=self._apply_manual).pack(side="left", padx=4)
        for key, label in QUICK:
            CTkButton(self.range_box, text=label, width=60, fg_color="white", text_color="#111827", border_width=1,
                      border_color="#D1D5DB", hover_color="#F3F4F6",
                      command=lambda k=key: self.set_quick(k)).pack(side="left", padx=2)

        self.cycle_box = CTkFrame(row, fg_color="transparent")
        self._choices = cycle_choices(self.cycles)
        CTkLabel(self.cycle_box, text="เดือน", text_color="#6B7280").pack(side="left")
        self.month_menu = CTkOptionMenu(self.cycle_box, values=["-"], width=190, command=lambda _v: self._on_cycle())
        self.month_menu.pack(side="left", padx=(4, 10))
        CTkLabel(self.cycle_box, text="ปี", text_color="#6B7280").pack(side="left")
        self.year_menu = CTkOptionMenu(self.cycle_box, values=list(self._choices) or ["-"], width=90,
                                       command=self._on_year)
        self.year_menu.pack(side="left", padx=4)
        cur = cc.find_cycle(self.cycles, today)
        if cur:
            self.show_cycle(cur["name_th"])

        self.range_box.pack(side="left")
        self.info = CTkLabel(self, text="", font=CTkFont(size=12), text_color="#374151", anchor="w")
        self.info.pack(fill="x", pady=(2, 0))
        if not self.cycles:
            self.mode.configure(state="disabled")

    # ---- ค่าที่เลือก ----
    def get_range(self):
        return self.d1, self.d2

    def selected_cycle(self):
        """รอบที่เลือกในโหมด "รอบคอม" ; โหมดช่วงวันที่คืน None"""
        return self._picked() if self.mode.get() == MODE_CYCLE else None

    def _picked(self):
        return self._choices.get(self.year_menu.get(), {}).get(self.month_menu.get())

    def show_cycle(self, name):
        """ตั้งช่องเดือน/ปีตามชื่อรอบ (เช่น "พ.ย. 2569") โดยยังไม่โหลดข้อมูล"""
        month, year = name.rsplit(" ", 1)
        self.year_menu.set(year)
        self.month_menu.configure(values=list(self._choices.get(year, {})) or ["-"])
        self.month_menu.set(month)

    def _on_year(self, year):
        months = list(self._choices.get(year, {}))
        self.month_menu.configure(values=months or ["-"])
        if self.month_menu.get() not in months:        # เช่น ช่วงพิเศษมีเฉพาะปี 2569
            self.month_menu.set(months[0] if months else "-")
        self._on_cycle()

    def set_range(self, d1, d2, notify=True):
        swapped = d1 > d2
        if swapped:
            d1, d2 = d2, d1
        self.d1, self.d2 = d1, d2
        self.from_sel.set_date(d1)
        self.to_sel.set_date(d2)
        if notify:
            self.on_change()
        return swapped

    def set_quick(self, key, notify=True):
        self.quick = key
        self.set_range(*quick_range(key, date.today()), notify=notify)

    def roll_over(self):
        """เปิดค้างข้ามวัน: ถ้าใช้ปุ่มด่วนอยู่ ให้เลื่อนช่วงตามวันใหม่ (ไม่แตะช่วงที่ผู้ใช้เลือกเอง)"""
        if date.today() != self._today:
            self._today = date.today()
            if self.quick:
                self.set_quick(self.quick, notify=False)

    def set_info(self, info):
        d1, d2 = self.d1, self.d2
        span = th_date(d1) if d1 == d2 else f"{th_date(d1)} – {th_date(d2)}"
        tgt = f"เป้าของช่วง {info['target']:,.0f} ({info['source']})" if info["target"] else f"ไม่มีเป้า ({info['source']})"
        text = f"ช่วงที่ดู {span} · วันทำงาน {info['work_days']} วัน · {tgt}"
        if self.mode.get() == MODE_RANGE and len(info.get("spans", ())) > 1:
            text += " · คร่อมรอบ: " + ", ".join(f"{name} {days} วัน" for name, days in info["spans"])
        if info["crosses_special"]:
            text += " · ⚠ ช่วงนี้มีช่วงพิเศษ 26–31 ธ.ค. (ไม่มีเป้า)"
        self.info.configure(text=text)

    # ---- เหตุการณ์ ----
    @staticmethod
    def _read(selector, fallback):
        try:
            return datetime.strptime(selector.get_date(), "%Y-%m-%d").date()
        except (TypeError, ValueError):
            return fallback

    def _apply_manual(self):
        self.quick = None
        if self.set_range(self._read(self.from_sel, self.d1), self._read(self.to_sel, self.d2), notify=False):
            from tkinter import messagebox
            messagebox.showinfo("ตัวกรองวันที่", "วันเริ่มอยู่หลังวันสิ้นสุด ระบบสลับให้แล้ว", parent=self)
        self.on_change()

    def _on_mode(self, mode):
        if mode == MODE_CYCLE:
            self.range_box.pack_forget()
            self.cycle_box.pack(side="left")
            self._on_cycle()
        else:
            self.cycle_box.pack_forget()
            self.range_box.pack(side="left")
            self.set_quick("today")

    def _on_cycle(self):
        cyc = self._picked()
        if cyc:
            self.quick = None
            self.d1, self.d2 = cyc["start_date"], cyc["end_date"]
            self.on_change()
