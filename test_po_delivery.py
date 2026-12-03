"""เทสต์กติกาวันของ B/C — รัน: python -m pytest test_po_delivery.py"""
from datetime import date

import po_delivery as pd_


def test_item_key_uses_code_then_name():
    assert pd_.item_key(" ab-1 ", "ชื่อ") == "AB-1"
    assert pd_.item_key(None, " เหล็กดัด ") == "เหล็กดัด"


def test_validate_b_not_after_c():
    ok = {"ready_date": "2026-12-11", "ready_time": "13:00", "pickup_date": "2026-12-11", "pickup_time": "16:00"}
    assert pd_.validate(ok) is None
    assert pd_.validate({}) is None
    assert pd_.validate(dict(ok, ready_time="17:00"))
    assert pd_.validate(dict(ok, ready_date="2026-12-12"))
    assert pd_.validate(dict(ok, ready_time="25:00"))
    assert pd_.validate({"pickup_time": "10:00"})


def test_diff_and_reason():
    old = {"ready_date": date(2026, 12, 10), "pickup_date": None, "supplier_status": None}
    same = {"ready_date": "2026-12-10", "ready_time": "", "supplier_status": "-"}
    assert pd_.diff(old, same) == []
    first_entry = pd_.diff({}, {"ready_date": "2026-12-10", "supplier_status": "กำลังผลิต"})
    assert len(first_entry) == 2 and not pd_.needs_reason(first_entry)
    assert pd_.needs_reason(pd_.diff(old, {"ready_date": "2026-12-11"}))
    assert not pd_.needs_reason(pd_.diff({"supplier_status": "กำลังผลิต"}, {"supplier_status": "ผลิตเสร็จ"}))


def _row(key="A", values=None, loaded=None, loaded_key=None):
    return {"item_key": key, "product_code": key, "product_name": "x", "values": values or {},
            "loaded": loaded or {}, "loaded_key": loaded_key, "reason": ""}


def test_merge_form_rows_writes_only_touched_items():
    day = {"pickup_date": "2026-12-10"}
    assert pd_.merge_form_rows([_row()]) == ([], None)
    assert pd_.merge_form_rows([_row(values=day, loaded=day, loaded_key="A")]) == ([], None)
    # เปลี่ยนรหัสสินค้าตอนแก้ PO → ย้ายค่าไปรหัสใหม่
    assert len(pd_.merge_form_rows([_row("B", day, day, "A")])[0]) == 1
    # SKU ซ้ำ: แถวว่างไม่ทับแถวที่กรอก ; กรอกไม่ตรงกัน = เตือน
    out, err = pd_.merge_form_rows([_row(), _row(values=day)])
    assert err is None and out[0]["values"]["pickup_date"] == "2026-12-10"
    assert pd_.merge_form_rows([_row(values=day), _row(values={"pickup_date": "2026-12-11"})])[1]
    assert pd_.merge_form_rows([_row(values={"pickup_time": "10:00"})])[1]


def test_lateness_compares_c_with_a():
    a = date(2026, 12, 12)
    level = lambda *args, **k: pd_.lateness(*args, **k)[0]
    assert pd_.lateness(None, None, None, ("2026-12-20", "")) is None
    assert level(a, "07:00", 0, None) == "unknown"
    assert level(a, "07:00", 0, ("2026-12-14", "")) == "late"
    assert level(a, "", 5, ("2026-12-14", "")) == "tight"
    assert level(a, "07:00", 0, ("2026-12-12", "16:00")) == "late"
    assert level(a, "", 0, ("2026-12-12", "")) == "tight"
    assert level(a, "", 0, ("2026-12-10", "")) == "ok"
    assert level(a, "", 0, ("2026-12-10", ""), missing=1) == "unknown"
    assert level(a, "", float("nan"), ("2026-12-13", ""), missing=1) == "late"


def test_latest_pickup_over_the_whole_so():
    items = [{"pickup_date": "2026-12-10", "pickup_time": "10:00"},
             {"pickup_date": "2026-12-11", "pickup_time": "16:00"}, {}]
    assert pd_.latest_pickup(items) == (("2026-12-11", "16:00"), 1)
    assert pd_.latest_pickup([{}]) == (None, 1)
