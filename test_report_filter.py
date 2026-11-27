from datetime import date

import pandas as pd

import commission_cycle as cc
import report_filter as rf

CYCLES = cc.default_cycles()
HOLIDAYS = {date(2026, 12, 5), date(2026, 12, 10), date(2026, 12, 31)}


def test_quick_ranges():
    today = date(2027, 1, 3)
    assert rf.quick_range("today", today) == (today, today)
    assert rf.quick_range("yesterday", today) == (date(2027, 1, 2), date(2027, 1, 2))
    assert rf.quick_range("last7", today) == (date(2026, 12, 28), today)
    assert rf.quick_range("mtd", today) == (date(2027, 1, 1), today)
    assert rf.quick_range("prev_month", today) == (date(2026, 12, 1), date(2026, 12, 31))


def test_full_cycle_target_equals_company_target():
    i = rf.range_info(CYCLES, date(2026, 10, 26), date(2026, 11, 25), set(), 1)
    assert i["work_days"] == 27
    assert round(i["target"], 2) == 11_000_000
    assert i["source"] == "เป้าบริษัท" and not i["crosses_special"]


def test_range_across_cycles_and_special_period():
    one = rf.range_info(CYCLES, date(2026, 11, 25), date(2026, 11, 25), HOLIDAYS, 0)
    two = rf.range_info(CYCLES, date(2026, 11, 25), date(2026, 11, 26), HOLIDAYS, 0)
    assert round(one["target"], 2) == round(11_000_000 / 27, 2)
    assert round(two["target"] - one["target"], 2) == round(11_000_000 / 24, 2)
    sp = rf.range_info(CYCLES, date(2026, 12, 26), date(2026, 12, 31), HOLIDAYS, 8_550_000)
    assert sp["target"] == 0 and sp["crosses_special"] and sp["work_days"] == 4


def test_summary_values():
    df = pd.DataFrame({"goods": [100.0, 300.0], "service": [10, 0], "ship": [0, 20], "paid": [117.7, 100.0],
                       "diff": [0.0, -242.4]})
    v = rf.summary_values(df)
    assert v[:2] == [400.0, 30.0]
    assert v[2] == 460.10 and v[3] == 2 and v[4] == 200.0
    assert round(v[5], 2) == 217.70 and round(v[6], 2) == 242.40
    assert rf.summary_values(df.iloc[0:0]) == [0.0, 0.0, 0.0, 0, 0.0, 0.0, 0.0]
