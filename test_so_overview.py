from datetime import date

import pandas as pd

import daily_report_sales as drs
import so_overview as so


def test_product_type():
    pt = so.product_type
    assert pt(warehouses=["คสค.00"]) == so.TRADE
    assert pt(warehouses=["คสค. 02", "คสค.03", "04"]) == so.STOCK
    assert pt(warehouses=["00", "คสค.03"]) == so.MIXED
    assert pt(warehouses=["01"], order_pur="1112-12 A") == so.TRADE         # ไม่มีรหัสคลังที่รู้จัก → ดูช่อง Order Pur
    assert pt(order_pur="stock") == so.STOCK and pt(order_pur="ST") == so.STOCK
    assert pt("สินค้าสั่งผลิต", ["คสค.00"], is_project=True) == so.MTO
    assert pt("สินค้าเทรด", is_project=True) == so.PROJECT
    assert pt(float("nan")) == so.UNKNOWN


def test_type_from_order_pur_sales_convention():
    f = so.type_from_order_pur
    assert f("ST") == f("Stock") == f("stock") == so.STOCK
    assert f("1117-06 K+P") == f("0915-05 K") == f("0826-02 A Rev.1") == f("0815-03 P / 0814 04 P") == so.TRADE
    assert f("1006-05 K + Stock") == f("ST+APC") == f("stock+0909-05 A") == so.MIXED
    assert f("") == f("  ") == f(None) == so.UNKNOWN
    assert so.product_type(warehouses=["คสค.00"], order_pur="ST") == so.TRADE   # มี PO แล้ว ยึดรหัสคลังใน PO


def test_purchase_label_vat_and_pay():
    assert so.purchase_label([]) == "-"
    assert so.purchase_label(["ST1", "ST2"]) == so.STOCK
    assert so.purchase_label(["PO1", "PO2"]) == "PO 2 ใบ"
    assert so.purchase_label(["ST1", "PO2"]) == "ผสม (ST 1 + PO 1)"
    assert so.vat_of(1000, 1070) == 70.0 and so.vat_of(1000, 1000) == 0.0
    assert so.pay_label(1070, 1070, 0) == "ครบ" and so.pay_label(1070, 0, 1070) == "ยังไม่ชำระ"
    assert so.pay_label(1000, 500, 500) == "มัดจำ 50%"


def _rows():
    raw = pd.DataFrame({
        "so_number": ["SO1", "SO2"], "customer_name": ["ก", "ข"], "status": ["Pending PU", "PO Sent"],
        "sale_key": ["A", "B"], "delivery": [date(2026, 11, 20), None], "pu": [None, "KOY"],
        "goods": [1000.0, 25000.0], "service": [0, 0], "ship": [0, 0], "paid": [0.0, 26750.0],
        "diff": [-1070.0, 0.0], "mp_pending": [False, False],
    })
    return drs.add_risk(drs.enrich(raw, date(2026, 11, 27)))


def test_build_and_filter_table():
    info = pd.DataFrame([("SO1", date(2026, 11, 18), "ส่งหน้างาน", so.STOCK, [], None, False)],
                        columns=["so_number", "bill_date", "delivery_type", "ptype", "po_numbers", "first_po", "is_project"]
                        ).set_index("so_number")
    t = so.build_table(_rows(), info)
    assert list(t["SO"]) == ["SO1", "SO2"]                       # ด่วนมาก่อน
    first, second = t.iloc[0], t.iloc[1]
    assert first["ก่อน VAT"] == 1000 and first["VAT 7%"] == 70 and first["ค้างชำระ"] == 1070
    assert second["D-x"] == "-" and second["วันส่ง"] == "-" and second["ประเภทงาน"] == so.UNKNOWN
    assert list(so.filter_table(t, "overdue")["SO"]) == ["SO1"]
    assert list(so.filter_table(t, "all", {"ค่าสินค้า": "25,000"})["SO"]) == ["SO2"]
    assert list(so.filter_table(t, "all", {"จัดซื้อ (PU)": "koy"})["SO"]) == ["SO2"]
    assert so.filter_table(t, "owe", {"SO": "so2"}).empty


def test_steps():
    assert so.step_index("Pending PU", False, False) == 0
    assert so.step_index("PO In Progress", True, False) == 1
    assert so.step_index("PO In Progress", True, True) == 2
    assert so.step_index("PO Sent", True, False) == 4


def test_sales_choice_wins_over_po_and_order_pur():
    pt = so.product_type
    assert pt(so_type="สินค้าสต็อค", warehouses=["คสค.00"], order_pur="PRICE") == so.STOCK
    assert pt(so_type="สินค้าเทรด", order_pur="ST") == so.TRADE
    assert pt(so_type="สินค้าสั่งผลิต", is_project=True) == so.MTO
    assert pt(so_type="ผสม (เทรด+สต็อค+สั่งผลิต)") == so.MIXED
    assert pt(so_type="สินค้าเทรด", is_project=True) == so.PROJECT
    assert pt(so_type=None, order_pur="ST") == so.STOCK                   # SO เก่าที่ยังไม่ได้เลือก
