from datetime import date, timedelta

import commission_cycle as cc


def test_cycles_cover_every_day_without_overlap():
    cycles = cc.default_cycles()
    d = cycles[0]["start_date"]
    for c in cycles:
        assert c["start_date"] == d, c["cycle_key"]
        d = c["end_date"] + timedelta(days=1)
    assert cycles[0]["start_date"] == date(2025, 12, 26)
    assert cycles[-1]["end_date"] == date(2027, 12, 31)


def test_find_cycle_boundaries():
    cycles = cc.default_cycles()
    key = lambda d: cc.find_cycle(cycles, d)["cycle_key"]
    assert key(date(2026, 11, 25)) == "2569-11"
    assert key(date(2026, 11, 26)) == "2569-12"
    assert key(date(2026, 12, 26)) == "2569-X"
    assert key(date(2027, 1, 1)) == "2570-01"
    assert key(date(2027, 1, 31)) == "2570-01"
    assert cc.find_cycle(cycles, date(2028, 1, 1)) is None


def test_targets():
    cycles = cc.default_cycles()
    get = lambda d: cc.target_for(cc.find_cycle(cycles, d), 8_550_000)
    assert get(date(2026, 11, 1)) == (11_000_000.0, "เป้าบริษัท")
    assert get(date(2026, 12, 28))[0] == 0.0
    assert get(date(2027, 1, 5)) == (8_550_000.0, "ผลรวมเป้ารายคน")
    assert cc.target_for(None, 100) == (100.0, "ผลรวมเป้ารายคน")
