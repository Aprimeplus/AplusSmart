"""เทสต์กติกาติดตามส่งของ/เลื่อนวันส่ง — รัน: python -m pytest test_delivery_tracking.py"""
from datetime import date

import delivery_tracking as dt


def row(**kw):
    base = {"requested_date": date(2026, 12, 12), "date_to_customer": date(2026, 12, 12), "delivery_date": None,
            "requested_time": "07:00", "requested_flex_days": 3}
    return dict(base, **kw)


def test_current_terms_drops_flex_after_reschedule():
    assert dt.current_terms(row()) == (date(2026, 12, 12), "07:00", 3)
    assert dt.current_terms(row(date_to_customer=date(2026, 12, 20))) == (date(2026, 12, 20), "07:00", 0)
    assert dt.current_terms(row(requested_date=None, requested_time=None, requested_flex_days=None)) == (
        date(2026, 12, 12), "", 0)


def test_so_result():
    assert dt.so_result(row(), []) == (None, "-", None)
    assert dt.so_result(row(), [{}])[0] == "unknown"
    assert dt.so_result(row(), [{"pickup_date": "2026-12-20"}])[:2] == ("late", "ของมาช้า 8 วัน")
    assert dt.so_result(row(), [{"pickup_date": "2026-12-10"}])[0] == "ok"
    # เลื่อนวันส่งออกไปแล้ว ของที่มาวันที่ 20 ก็ทัน
    assert dt.so_result(row(date_to_customer=date(2026, 12, 22)), [{"pickup_date": "2026-12-20"}])[0] == "ok"


def test_check_reschedule():
    old, new, today = date(2026, 12, 12), date(2026, 12, 20), date(2026, 12, 4)
    ok = lambda *a, **k: dt.check_reschedule(*a, today=today, **k)
    assert ok(old, "", new, "", "ซัพช้า") is None
    assert ok(old, "", old, "09:00", "ลูกค้าขอ") is None
    assert ok(old, "", None, "", "x")
    assert ok(old, "", old, "", "x")
    assert ok(old, "", new, "25:00", "x")
    assert ok(old, "", date(2026, 12, 1), "", "x")
    assert ok(old, "", new, "", "  ")
    assert ok(old, "", new, "", "x", bill_date=date(2026, 12, 25))


def test_who_can_reschedule():
    assert dt.can_reschedule("Sales Manager", "SM", "S1", "PO Sent")
    assert dt.can_reschedule("Sale", "S1", "S1", "Pending PU")
    assert not dt.can_reschedule("Sale", "S2", "S1", "PO Sent")
    assert not dt.can_reschedule("Sale Support", "S1", "S1", "PO Sent")
    assert not dt.can_reschedule("Purchasing Staff", "P", "S1", "PO Sent")
    assert not dt.can_reschedule("Sales Manager", "SM", "S1", "Paid")


def test_sales_groups_by_urgency():
    today = date(2026, 12, 4)
    group = lambda day: dt.sales_group({"current": day}, today)
    assert [group(date(2026, 12, 3)), group(today), group(date(2026, 12, 11)), group(date(2026, 12, 12)), group(None)] == [
        "past", "week", "week", "later", "none"]
    assert dt.days_text(-3) == "เลยมา 3 วัน" and dt.days_text(1) == "พรุ่งนี้" and dt.days_text(16) == "อีก 16 วัน"


def test_delivered_so_leaves_the_pending_tiles():
    today = date(2026, 12, 4)
    row = {"current": date(2026, 12, 1), "delivered": date(2026, 12, 2), "level": "late", "moved": 1}
    assert dt.sales_group(row, today) == "done"
    assert [k for k, _n, _c, f in dt.SALES_TILES if f(row, today)] == ["done"]
    assert dt.delivery_outcome(date(2026, 12, 2), date(2026, 12, 1)) == ("late", "ส่งช้า 1 วัน")
    assert dt.delivery_outcome(date(2026, 12, 1), date(2026, 12, 1)) == ("ok", "ส่งตรงนัด")
    assert dt.delivery_outcome(date(2026, 11, 29), date(2026, 12, 1)) == ("ok", "ส่งก่อนนัด 2 วัน")
    assert dt.can_confirm("Sale", "S1", "S1", "Paid") and not dt.can_confirm("Sale", "S2", "S1", "PO Sent")


def test_date_tiles_add_up_to_the_total():
    today = date(2026, 12, 4)
    rows = [{"current": c, "delivered": d, "level": "late", "moved": 1} for c, d in (
        (date(2026, 12, 1), None), (today, None), (date(2026, 12, 30), None), (None, None), (today, today))]
    count = {k: sum(f(r, today) for r in rows) for k, _n, _c, f in dt.SALES_TILES}
    assert count["all"] == sum(count[k] for k in dt.DATE_TILES) == 4


def test_purchasing_moves_ignore_first_entry_and_group_one_save():
    row = lambda field, old, new, at=1: {"field": field, "old_value": old, "new_value": new, "changed_at": at,
                                         "po_id": 1, "item_key": "A", "reason": "ซัพช้า"}
    assert dt.purchasing_moves([row("pickup_date", None, "2026-12-05"), row("supplier_status", "x", "ล่าช้า")]) == []
    moves = dt.purchasing_moves([row("ready_date", "2026-12-04", "2026-12-08", 2),
                                 row("pickup_date", "2026-12-05", "2026-12-09", 2)])
    assert len(moves) == 1
    assert moves[0]["text"] == "รับของ 05/12/69 → 09/12/69, ผลิตเสร็จ 04/12/69 → 08/12/69"
