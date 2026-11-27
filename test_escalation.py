from datetime import date

import pandas as pd

import daily_report_executive as ex


def test_urgent_work_days():
    # ส่ง 26/11 (พฤหัส): เริ่มด่วน 25/11
    d = date(2026, 11, 26)
    assert ex.urgent_work_days(d, None, date(2026, 11, 26)) == 1          # วันส่ง = ยังไม่เกิน 1 วัน
    assert ex.urgent_work_days(d, None, date(2026, 11, 27)) == 2          # เลยกำหนด 1 วัน
    assert ex.urgent_work_days(d, date(2026, 11, 27), date(2026, 11, 27)) == 0   # เพิ่งเปิด SO วันนี้
    assert ex.urgent_work_days(date(2026, 11, 28), None, date(2026, 11, 30)) == 2  # ข้ามอาทิตย์ 29/11


def _df():
    return pd.DataFrame({
        "so_number": ["A", "B", "C", "D"],
        "level": ["urgent", "watch", "urgent", "normal"],
        "reasons": [[("DL-03", "x")], [("PY-01", "y")], [("DL-04", "z"), ("DQ-01", "q")], []],
        "goods": [1000.0, 600000.0, 700000.0, 900000.0],
        "delivery": [date(2026, 11, 20), date(2026, 12, 20), date(2026, 11, 28), date(2026, 12, 1)],
    })


def test_team_counts():
    c = ex.team_counts(_df())
    assert c["ฝ่ายจัดซื้อ"] == (["A", "C"], [])
    assert c["ฝ่ายขาย"] == ([], ["B", "C"])


def test_escalations():
    out = dict(ex.escalations(_df(), {}, ["D"], date(2026, 11, 27)))
    assert set(out) == {"A", "B", "C", "D"}
    assert out["A"][0].startswith("ด่วนติดต่อกัน")
    assert out["B"] == ["ดีล 600,000 มีความเสี่ยง"]
    assert out["C"] == ["ดีล 700,000 มีความเสี่ยง"]          # ด่วนยังไม่เกิน 1 วัน
    assert out["D"] == ["รอผู้บริหารอนุมัติ PO"]             # ดีลใหญ่แต่ไม่มีความเสี่ยง ไม่นับข้อดีล
    assert ex.escalations(_df().iloc[0:0], {}, [], date(2026, 11, 27)) == []
