"""กดบันทึก PO โดยไม่เปลี่ยนค่า ไม่ถือว่าแก้"""
from datetime import date
from decimal import Decimal

import post_verify_alerts as pva


def snap(header, items=(), payments=()):
    norm = lambda d: {k: pva._normal(v) for k, v in d.items()}
    return {"header": norm(header), "items": [norm(i) for i in items], "payments": [norm(p) for p in payments]}


def test_blank_zero_and_rounding_are_the_same():
    before = snap({"credit_term": None, "relocation_cost": None, "wht": False, "grand_total": Decimal("2332.69"), "name": "ก "})
    after = snap({"credit_term": "", "relocation_cost": 0.0, "wht": None, "grand_total": 2332.6900001, "name": "ก"})
    assert pva.po_changed_fields(before, after) == []


def test_real_changes_are_reported():
    before = snap({"grand_total": 100.0, "supplier_name": "A", "d": date(2026, 11, 1)},
                  [{"product_name": "x", "quantity": 1}], [{"amount": 100}])
    after = snap({"grand_total": 101.0, "supplier_name": "A", "d": date(2026, 11, 2)},
                 [{"product_name": "x", "quantity": 2}], [])
    assert pva.po_changed_fields(before, after) == ["d", "grand_total", "รายการสินค้า", "การจ่ายเงิน"]
