"""ตารางรอบคอมมิชชั่น + เป้าบริษัทต่อรอบ (DEV-SPEC-RISK-6911-001 หัวข้อ 3.1–3.2)

ปี 2569 ใช้รอบ 26–25 · 26–31 ธ.ค. 2569 เป็นช่วงพิเศษ (เข้ารอบ ม.ค. 2570) · ตั้งแต่ปี 2570 ใช้เดือนปฏิทิน
ข้อมูลอยู่ในตาราง commission_cycle (สร้างด้วย migrations/migrate_add_commission_cycle.py)
ถ้ายังไม่มีตาราง load_cycles คืน [] และหน้าจอใช้วิธีเดิม
"""
import calendar
import traceback
from datetime import date

import pandas as pd

NORMAL, SPECIAL = "NORMAL", "SPECIAL"
_MONTHS = ["", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]


def default_cycles():
    """รอบตั้งต้นปี 2569–2570 (ยังไม่ใส่เป้า ยกเว้นรอบที่สเปกกำหนด พ.ย./ธ.ค. 2569 = 11 ล้าน)"""
    targets = {"2569-11": 11_000_000, "2569-12": 11_000_000}
    out = []

    def add(key, name, start, end, ctype=NORMAL, map_to=None):
        out.append(dict(cycle_key=key, name_th=name, start_date=start, end_date=end, cycle_type=ctype,
                        map_to_cycle=map_to, company_target=targets.get(key)))

    for m in range(1, 13):                                   # 2569 (ค.ศ. 2026): 26 เดือนก่อน – 25 เดือนนี้
        py, pm = (2025, 12) if m == 1 else (2026, m - 1)
        add(f"2569-{m:02d}", f"{_MONTHS[m]} 2569", date(py, pm, 26), date(2026, m, 25))
    add("2569-X", "ช่วงพิเศษ 26–31 ธ.ค. 2569", date(2026, 12, 26), date(2026, 12, 31), SPECIAL, "2570-01")
    for m in range(1, 13):                                   # 2570 (ค.ศ. 2027): เดือนปฏิทิน
        add(f"2570-{m:02d}", f"{_MONTHS[m]} 2570", date(2027, m, 1), date(2027, m, calendar.monthrange(2027, m)[1]))
    return out


def find_cycle(cycles, d):
    """รอบที่ครอบวันที่ d หรือ None"""
    for c in cycles:
        if c["start_date"] <= d <= c["end_date"]:
            return c
    return None


def load_cycles(engine):
    try:
        df = pd.read_sql_query("SELECT cycle_key, name_th, start_date, end_date, cycle_type, map_to_cycle, "
                               "company_target, is_locked FROM commission_cycle ORDER BY start_date", engine)
    except Exception:
        traceback.print_exc()
        return []
    out = []
    for r in df.to_dict("records"):
        r["start_date"] = pd.Timestamp(r["start_date"]).date()
        r["end_date"] = pd.Timestamp(r["end_date"]).date()
        r["company_target"] = None if pd.isna(r["company_target"]) else float(r["company_target"])
        r["is_locked"] = bool(r["is_locked"])
        r["map_to_cycle"] = r["map_to_cycle"] if isinstance(r["map_to_cycle"], str) else None
        out.append(r)
    return out


def spanned(cycles, d1, d2):
    """[(รอบ, จำนวนวันของช่วง d1–d2 ที่อยู่ในรอบนั้น)] เรียงตามวันที่"""
    out = []
    for c in cycles:
        days = (min(d2, c["end_date"]) - max(d1, c["start_date"])).days + 1
        if days > 0:
            out.append((c, days))
    return sorted(out, key=lambda x: x[0]["start_date"])


def dominant_cycle(cycles, d1, d2):
    """รอบที่ช่วง d1–d2 ครอบวันมากที่สุด (เท่ากันเอารอบหลัง) ; ไม่มีรอบครอบเลยคืน None"""
    found = spanned(cycles, d1, d2)
    return max(found, key=lambda x: (x[1], x[0]["start_date"]))[0] if found else None


def round_of(cycle):
    """(เดือน, ปี ค.ศ.) ของรอบค่าคอมที่ระบุในใบ SO (commissions.commission_month/year)
    ช่วงพิเศษไม่มีช่องรอบในใบ SO → None (นับตามวันที่แทน)"""
    if not cycle or cycle["cycle_type"] != NORMAL:
        return None
    year_be, month = cycle["cycle_key"].split("-")
    return int(month), int(year_be) - 543


def target_for(cycle, personal_total):
    """(เป้า, ที่มา) ของรอบ — เป้าบริษัทถ้าตั้งไว้ · ช่วงพิเศษไม่มีเป้า · ยังไม่ตั้ง ใช้ผลรวมเป้ารายคน (แบบเดิม)"""
    if cycle:
        if cycle["company_target"]:
            return float(cycle["company_target"]), "เป้าบริษัท"
        if cycle["cycle_type"] == SPECIAL:
            return 0.0, "ช่วงพิเศษ ไม่มีเป้า"
    return float(personal_total or 0), "ผลรวมเป้ารายคน"


def save_targets(conn, targets, user):
    """targets = {cycle_key: จำนวนเงิน หรือ None} — รอบที่ปิดแล้ว (is_locked) ไม่ถูกแก้ · คืนจำนวนรอบที่เปลี่ยน"""
    changed = 0
    try:
        with conn.cursor() as cur:
            for key, amount in targets.items():
                cur.execute("UPDATE commission_cycle SET company_target = %s, updated_by = %s, updated_at = NOW() "
                            "WHERE cycle_key = %s AND NOT is_locked AND company_target IS DISTINCT FROM %s",
                            (amount, user, key, amount))
                changed += cur.rowcount
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    return changed
