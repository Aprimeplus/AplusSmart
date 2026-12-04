# pu_wait.py
# SLA ของงานในช่อง "รอจัดซื้อรับงาน" (SO สถานะ Pending PU) — ใช้ร่วมกันทั้งกระดานจัดซื้อและรายงานฝ่ายขาย
#
# กติกาตามที่ PM สั่ง (มติ 2 ธ.ค. 2569):
#   อายุงาน = จำนวนวันทำงาน นับจากวันเปิด SO (bill_date) ถึงวันนี้ ; วันเปิด SO เอง = D+0
#   SLA ตามประเภทงาน (ตั้งค่าได้ ตาราง pu_wait_sla): Stock 1 วัน · Trade 1 วัน · MT 2 วัน
#   อายุ > SLA → ป้ายสีแดง D+2, D+3 … ; อายุ = SLA → ส้ม (วันสุดท้ายที่ยังทัน) ; น้อยกว่า → เทา
# ค่าที่ PM ไม่ได้ระบุ (ให้ยืนยัน): โครงการ = 2 วัน (เหมือน MT) · ผสม / ไม่ทราบ = 1 วัน (เหมือน Trade)
# วันทำงาน = จันทร์–เสาร์ ไม่รวมวันหยุดบริษัท (ตาราง company_holidays) เหมือนที่หน้าผู้บริหารใช้
from datetime import timedelta

import pandas as pd

WORK_WEEKDAYS = (0, 1, 2, 3, 4, 5)
TYPES = ["Stock", "Trade", "MT", "โครงการ", "ผสม", "ไม่ทราบ"]
DEFAULT_SLA = {"Stock": 1, "Trade": 1, "MT": 2, "โครงการ": 2, "ผสม": 1, "ไม่ทราบ": 1}
TABLE = "pu_wait_sla"
EDIT_ROLES = ("Director", "Purchasing Manager", "Sales Manager")
MAX_DAYS = 30

CREATE_SQL = f"""
CREATE TABLE IF NOT EXISTS {TABLE} (
    order_type TEXT PRIMARY KEY,
    sla_days   INTEGER NOT NULL CHECK (sla_days BETWEEN 0 AND {MAX_DAYS}),
    updated_by TEXT,
    updated_at TIMESTAMP
)"""

LEVEL_RANK = {"red": 0, "orange": 1, "gray": 2}


def load_rules(engine):
    """{ประเภทงาน: วัน SLA} ; ยังไม่มีตาราง/อ่านไม่ได้ ใช้ค่าเริ่มต้น"""
    rules = dict(DEFAULT_SLA)
    try:
        df = pd.read_sql_query(f"SELECT order_type, sla_days FROM {TABLE}", engine)
        saved = dict(zip(df["order_type"], df["sla_days"]))
        if "MTO" in saved:                       # ชื่อเดิมของ MT — ค่าที่เคยตั้งไว้ต้องไม่หาย
            saved.setdefault("MT", saved["MTO"])
        for t, d in saved.items():
            if t in rules:
                rules[t] = int(d)
    except Exception:
        pass
    return rules


def save_rules(conn, rules, by_user):
    """บันทึกค่า SLA ทั้งชุด (ผู้เรียก commit เอง)"""
    with conn.cursor() as cur:
        cur.execute(CREATE_SQL)
        for t in TYPES:
            days = int(rules[t])
            if not 0 <= days <= MAX_DAYS:
                raise ValueError(f"{t}: SLA ต้องอยู่ระหว่าง 0–{MAX_DAYS} วัน")
            cur.execute(f"""INSERT INTO {TABLE} (order_type, sla_days, updated_by, updated_at) VALUES (%s, %s, %s, NOW())
                            ON CONFLICT (order_type) DO UPDATE
                            SET sla_days = EXCLUDED.sla_days, updated_by = EXCLUDED.updated_by, updated_at = NOW()""",
                        (t, days, by_user))


def load_holidays(engine):
    try:
        hol = pd.read_sql_query("SELECT holiday_date FROM company_holidays", engine)
        return [pd.Timestamp(x).date() for x in hol["holiday_date"]]
    except Exception:
        return []


def working_age(opened, today, holidays=()):
    """จำนวนวันทำงานหลังวันเปิด SO ถึงวันนี้ (วันเปิด = 0) ; ไม่มีวันเปิด = None"""
    if opened is None or pd.isna(opened):
        return None
    if hasattr(opened, "date"):
        opened = opened.date()
    if today <= opened:
        return 0
    hol = set(holidays)
    n, d = 0, opened + timedelta(days=1)
    while d <= today:
        if d.weekday() in WORK_WEEKDAYS and d not in hol:
            n += 1
        d += timedelta(days=1)
    return n


def level_of(age, sla):
    if age is None:
        return "gray"
    return "red" if age > sla else ("orange" if age == sla else "gray")


def label_of(age):
    return "-" if age is None else f"D+{age}"


def enrich(df, rules, holidays, today, type_col="ptype", opened_col="bill_date"):
    """เติม age / sla / over / level / label ให้ทุกแถว (ผู้เรียกเลือกใช้เฉพาะแถวที่รอรับงาน)"""
    df = df.copy()
    if df.empty:
        for c in ("age", "sla", "over", "level", "label"):
            df[c] = pd.Series(dtype=object)
        return df
    ages = [working_age(o, today, holidays) for o in df[opened_col]]
    slas = [int(rules.get(t, rules["ไม่ทราบ"])) for t in df[type_col]]
    df["age"] = ages
    df["sla"] = slas
    df["over"] = [0 if a is None else max(a - s, 0) for a, s in zip(ages, slas)]
    df["level"] = [level_of(a, s) for a, s in zip(ages, slas)]
    df["label"] = [label_of(a) for a in ages]
    return df


_SQL_WAIT = """
SELECT DISTINCT ON (c.so_number) c.so_number, c.customer_name, c.sale_key,
       COALESCE(c.sales_service_amount, 0) AS goods,
       COALESCE(c.date_to_customer, c.delivery_date) AS delivery,
       c.bill_date::date AS bill_date,
       COALESCE(NULLIF(c.user_key, ''), NULL) AS pu
FROM commissions c
WHERE c.is_active = 1 AND c.status = 'Pending PU'
  -- มี PO ที่รออนุมัติแล้ว = จัดซื้อรับงานแล้ว (กระดานจัดซื้อแสดงในช่อง "รออนุมัติ PO") ไม่นับเป็นรอรับงาน
  AND NOT EXISTS (SELECT 1 FROM purchase_orders pp WHERE pp.so_number = c.so_number AND pp.status = 'Pending Approval')
ORDER BY c.so_number, c.id DESC
"""


def load_wait(engine, today, holidays=None, rules=None):
    """งานรอจัดซื้อรับงานทั้งหมด ณ ตอนนี้ (ไม่ตัดงานค้างเก่า — ค้างนานยิ่งต้องเห็น) พร้อมอายุและสถานะ SLA"""
    import so_overview                    # import ตอนใช้ กันวนกับโมดูลที่ import ไฟล์นี้
    raw = pd.read_sql_query(_SQL_WAIT, engine)
    rules = rules or load_rules(engine)
    holidays = load_holidays(engine) if holidays is None else holidays
    info = so_overview.load_info(engine, list(raw["so_number"]))
    raw["ptype"] = raw["so_number"].map(info["ptype"].to_dict()).fillna(so_overview.UNKNOWN)
    raw["delivery"] = pd.to_datetime(raw["delivery"]).dt.date
    raw["goods"] = pd.to_numeric(raw["goods"], errors="coerce").fillna(0.0)
    df = enrich(raw, rules, holidays, today)
    return df.sort_values(["over", "age", "so_number"], ascending=[False, False, True],
                          key=lambda s: s if s.name == "so_number" else s.fillna(-1)).reset_index(drop=True)


def rule_text(rules):
    """ข้อความสรุปกติกา เช่น 'Stock/Trade ≤ 1 วัน · MT ≤ 2 วัน'"""
    groups = {}
    for t in ("Stock", "Trade", "MT"):
        groups.setdefault(rules[t], []).append(t)
    return " · ".join(f"{'/'.join(ts)} ≤ {d} วัน" for d, ts in sorted(groups.items()))


# ----------------------------------------------------------------------------- หน้าตั้งค่า
def open_settings(master, app_container, on_saved=None):
    import tkinter as tk
    from tkinter import messagebox
    from customtkinter import CTkToplevel, CTkLabel, CTkEntry, CTkButton, CTkFont, CTkFrame

    rules = load_rules(app_container.pg_engine)
    can_edit = getattr(app_container, "current_user_role", None) in EDIT_ROLES
    win = CTkToplevel(master)
    win.title("ตั้งค่า SLA งานรอจัดซื้อรับงาน")
    win.geometry("430x470")
    win.transient(master)
    CTkLabel(win, text="SLA งานรอจัดซื้อรับงาน", font=CTkFont(size=16, weight="bold")).pack(anchor="w", padx=20, pady=(16, 2))
    CTkLabel(win, text="นับเป็นวันทำงานจากวันเปิด SO · อายุเกินค่าที่ตั้ง = ป้ายแดง D+2, D+3 …",
             font=CTkFont(size=11), text_color="#6B7280", wraplength=390, justify="left").pack(anchor="w", padx=20, pady=(0, 10))
    form = CTkFrame(win, fg_color="transparent")
    form.pack(fill="x", padx=20)
    entries = {}
    for i, t in enumerate(TYPES):
        CTkLabel(form, text=t, width=110, anchor="w").grid(row=i, column=0, pady=5)
        e = CTkEntry(form, width=70, justify="center")
        e.insert(0, str(rules[t]))
        if not can_edit:
            e.configure(state="disabled")
        e.grid(row=i, column=1, pady=5, padx=(0, 8))
        CTkLabel(form, text="วัน", text_color="#6B7280").grid(row=i, column=2, sticky="w")
        if t in ("โครงการ", "ผสม", "ไม่ทราบ"):
            CTkLabel(form, text="(ยังไม่ได้ระบุ — ค่าเริ่มต้น)", font=CTkFont(size=10), text_color="#9CA3AF").grid(row=i, column=3, padx=8)
        entries[t] = e
    note = ("แก้ไขได้เฉพาะกรรมการ / ผจก.จัดซื้อ / ผจก.ขาย" if not can_edit else
            "ใส่ 0 = ต้องรับงานภายในวันเปิด SO เลย")
    CTkLabel(win, text=note, font=CTkFont(size=11), text_color="#6B7280").pack(anchor="w", padx=20, pady=(10, 0))

    def save():
        try:
            new = {t: int(entries[t].get().strip()) for t in TYPES}
            conn = app_container.get_connection()
            try:
                save_rules(conn, new, getattr(app_container, "current_user_key", None))
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                app_container.release_connection(conn)
        except ValueError as e:
            messagebox.showwarning("ค่าไม่ถูกต้อง", f"กรอกจำนวนวันเป็นเลขจำนวนเต็ม 0–{MAX_DAYS}\n{e}", parent=win)
            return
        except Exception as e:
            messagebox.showerror("Error", f"บันทึกไม่สำเร็จ: {e}", parent=win)
            return
        win.destroy()
        if on_saved:
            on_saved()

    row = CTkFrame(win, fg_color="transparent")
    row.pack(fill="x", padx=20, pady=18)
    CTkButton(row, text="บันทึก", width=110, command=save, state="normal" if can_edit else "disabled").pack(side="left")
    CTkButton(row, text="ปิด", width=90, fg_color="#6B7280", hover_color="#4B5563", command=win.destroy).pack(side="left", padx=10)
    return win
