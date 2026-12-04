"""SLA งานรอจัดซื้อรับงาน (pu_wait.py)"""
from datetime import date

import pandas as pd

import pu_wait as pw

RULES = dict(pw.DEFAULT_SLA)
MON = date(2026, 12, 7)          # จันทร์


def test_age_counts_working_days_after_open_day():
    assert pw.working_age(MON, MON) == 0
    assert pw.working_age(MON, date(2026, 12, 8)) == 1
    assert pw.working_age(MON, date(2026, 12, 9)) == 2


def test_age_skips_sunday_and_holidays():
    sat = date(2026, 12, 5)
    assert pw.working_age(sat, date(2026, 12, 7)) == 1          # เสาร์ → จันทร์ ข้ามอาทิตย์
    assert pw.working_age(sat, date(2026, 12, 7), holidays=[date(2026, 12, 7)]) == 0
    assert pw.working_age(None, MON) is None


def test_level_rules_stock_trade_one_day_mto_two_days():
    assert pw.level_of(1, 1) == "orange" and pw.level_of(2, 1) == "red" and pw.level_of(0, 1) == "gray"
    assert pw.level_of(2, 2) == "orange" and pw.level_of(3, 2) == "red"
    assert pw.label_of(3) == "D+3" and pw.label_of(None) == "-"


def test_enrich_uses_type_and_reports_days_over():
    df = pd.DataFrame({"ptype": ["Stock", "Trade", "MT", "MT", "ไม่ทราบ"],
                       "bill_date": [date(2026, 12, 4), date(2026, 12, 7), date(2026, 12, 4), date(2026, 12, 7), None]})
    out = pw.enrich(df, RULES, [], date(2026, 12, 9))
    assert list(out["age"][:4]) == [4, 2, 4, 2] and pd.isna(out["age"].iloc[4])
    assert list(out["level"]) == ["red", "red", "red", "orange", "gray"]
    assert list(out["over"]) == [3, 1, 2, 0, 0]
    assert list(out["label"]) == ["D+4", "D+2", "D+4", "D+2", "-"]


def test_enrich_empty_frame():
    out = pw.enrich(pd.DataFrame({"ptype": [], "bill_date": []}), RULES, [], MON)
    assert out.empty and {"age", "sla", "over", "level", "label"} <= set(out.columns)


def test_rule_text_groups_equal_days():
    assert pw.rule_text(RULES) == "Stock/Trade ≤ 1 วัน · MT ≤ 2 วัน"


def test_saved_sla_under_old_name_mto_still_applies(monkeypatch):
    def rules_from(rows):
        monkeypatch.setattr(pw.pd, "read_sql_query", lambda *a, **k: pd.DataFrame(rows, columns=["order_type", "sla_days"]))
        return pw.load_rules(None)

    assert rules_from([("MTO", 5)])["MT"] == 5
    assert rules_from([("MTO", 5), ("MT", 3)])["MT"] == 3
