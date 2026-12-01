from datetime import date

import pandas as pd

import commission_cycle as cc
import report_filter as rf

CYCLES = cc.default_cycles()


def test_round_of():
    pick = lambda d: cc.round_of(cc.find_cycle(CYCLES, d))
    assert pick(date(2026, 11, 25)) == (11, 2026)
    assert pick(date(2026, 11, 26)) == (12, 2026)
    assert pick(date(2027, 1, 15)) == (1, 2027)
    assert pick(date(2026, 12, 28)) is None                 # ช่วงพิเศษ นับตามวันที่
    assert cc.round_of(None) is None


def test_round_status():
    df = pd.DataFrame({"goods": [100.0, 50.0, 30.0], "status": ["HR Verified", "PO Sent", "Paid"],
                       "payout_id": [None, None, 7]})
    st = rf.round_status(df)
    assert st == {"final": False, "checked": 130.0, "pending": 50.0, "company": 0.0}
    assert rf.status_text(st).startswith("ยังไม่สรุป")
    paid = pd.DataFrame({"goods": [10.0], "status": ["Paid"], "payout_id": [1]})
    assert rf.round_status(paid)["final"] is True
    assert rf.round_status(df.iloc[0:0])["final"] is False


def test_cycle_choices_by_year_and_month():
    ch = rf.cycle_choices(CYCLES)
    assert list(ch) == ["2569", "2570"]
    assert list(ch["2569"])[:2] == ["ม.ค.", "ก.พ."] and len(ch["2569"]) == 13 and len(ch["2570"]) == 12
    assert ch["2569"]["พ.ย."]["cycle_key"] == "2569-11"
    assert ch["2569"]["ช่วงพิเศษ 26–31 ธ.ค."]["cycle_key"] == "2569-X"


def test_company_jobs_do_not_block_a_paid_round():
    df = pd.DataFrame({"goods": [100.0, 40.0], "status": ["Paid", "PO Sent"], "payout_id": [1, None],
                       "sale_key": ["ILADA", "Sale Center"]})
    st = rf.round_status(df)
    assert st == {"final": True, "checked": 100.0, "pending": 0.0, "company": 40.0}
    assert "งานบริษัท" in rf.status_text(st)


def test_dominant_cycle_of_a_range():
    key = lambda a, b: cc.dominant_cycle(CYCLES, a, b)["cycle_key"]
    assert key(date(2026, 10, 25), date(2026, 11, 26)) == "2569-11"      # คร่อม 3 รอบ ส่วนใหญ่คือ พ.ย.
    assert key(date(2026, 11, 28), date(2026, 11, 28)) == "2569-12"      # วันเดียว = รอบของวันนั้น
    assert key(date(2026, 11, 25), date(2026, 11, 26)) == "2569-12"      # เท่ากัน เอารอบหลัง
    assert [(c["cycle_key"], n) for c, n in cc.spanned(CYCLES, date(2026, 10, 25), date(2026, 11, 26))] == [
        ("2569-10", 1), ("2569-11", 31), ("2569-12", 1)]
    assert cc.dominant_cycle(CYCLES, date(2030, 1, 1), date(2030, 1, 2)) is None

