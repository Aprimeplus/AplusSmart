"""ค่าขนส่งที่ลงเป็นรายการใน PO (EXP-0006, EXP-0174) นับเป็นค่ารถ ตั้งแต่รอบ พ.ย. 2569"""
import pandas as pd

import business_logic as bl


def run(period, so_ship, po_ship_field, item, cost=10_000.0, sales=20_000.0):
    df = pd.DataFrame([{"so_number": "SO1", "sales_service_amount": sales, "final_cost_amount": cost,
                        "cost_multiplier": 1.03, "shipping_cost": so_ship, "shipping_to_site_cost": po_ship_field,
                        "po_transport_item_cost": item}])
    return bl.calculate_monthly_commission("Plan A", df, operating_fee=0, min_sales_target=0,
                                           period=period)["so_breakdown_df"].iloc[0]


def test_item_is_not_product_cost_when_customer_pays_enough():
    r = run((2026, 11), so_ship=1500.0, po_ship_field=500.0, item=800.0)
    assert r["ยอดขาย"] == 20_000.0                                         # ค่ารถไม่เกินที่เก็บ ไม่หัก
    assert round(r["กำไรสุทธิ"], 2) == round(20_000 - (10_000 - 800) * 1.03, 2)


def test_excess_transport_is_deducted_from_sales_without_multiplier():
    r = run((2026, 11), so_ship=900.0, po_ship_field=500.0, item=800.0)
    assert r["ยอดขาย"] == 20_000.0 - 400.0                                  # (500+800) − 900
    assert round(r["กำไรสุทธิ"], 2) == round(19_600 - 9_200 * 1.03, 2)


def test_rounds_before_november_are_unchanged():
    r = run((2026, 10), so_ship=900.0, po_ship_field=500.0, item=800.0)
    assert r["ยอดขาย"] == 20_000.0
    assert round(r["กำไรสุทธิ"], 2) == round(20_000 - 10_000 * 1.03, 2)    # ยังนับเป็นต้นทุนสินค้า
