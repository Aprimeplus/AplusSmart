import pandas as pd
import numpy as np


def calculate_reserve_release_ratio(project_gp_pct):
    """
    งานโครงการ (Multi-Lot Project) — 3b GP True-Up ตอนปิดโปรเจกต์ (POL-KPI-PROJECT-001 หน้า 10):
    ตัดสินว่า Commission Reserve ที่กันไว้ (50% ต่อ Lot) จะจ่ายคืนกี่ % ตาม GP จริงรวมทั้งโปรเจกต์
        GP >= 15%        -> จ่ายเต็ม 100%
        GP 7.50% - 14.99% -> จ่ายตามสัดส่วน = GP จริง / 15%  (เช่น GP=8% -> 8/15 = 53.33%, ตรงกับ
                             ตัวอย่างในเอกสารเป๊ะ — ไม่ใช่ linear interpolation ระหว่าง 7.5-15%)
        GP < 7.50% หรือติดลบ -> ริบทั้งหมด (0%)
    คืนค่าเป็นสัดส่วน 0.0-1.0
    """
    if project_gp_pct >= 15:
        return 1.0
    if project_gp_pct >= 7.5:
        return min(1.0, project_gp_pct / 15.0)
    return 0.0


def _lot_split_debug_rows(group_df, rate):
    """แยกยอดขาย/ค่าคอมในกลุ่ม (Normal หรือ Below Tier) ว่าส่วนไหนมาจาก SO ปกติ ส่วนไหนมาจาก SO Lot
    ไม่คืนแถวเลยถ้ารอบนี้ไม่มี SO Lot ในกลุ่มนั้น (หน้าจอจะได้ไม่รก)"""
    if 'is_project_lot' not in group_df.columns or group_df.empty:
        return []
    mask = group_df['is_project_lot'].fillna(False).astype(bool)
    if not mask.any():
        return []
    lot, normal = group_df[mask], group_df[~mask]
    return [
        {"รายการ": "     ↳ จาก SO ปกติ", "ค่า": f"ยอดขาย {normal['sales_service_amount'].sum():,.2f} → ค่าคอมฯ {normal['profit'].sum() * rate:,.2f}"},
        {"รายการ": "     ↳ จาก SO Lot ของโปรเจกต์", "ค่า": f"ยอดขาย {lot['sales_service_amount'].sum():,.2f} → ค่าคอมฯ {lot['profit'].sum() * rate:,.2f}"},
    ]


def build_lot_summary_rows(calculated_commission, commission_project, lot_pay_now, lot_reserve):
    """แถวสรุปที่แยกชัดว่าค่าคอมก้อนนี้มาจากไหน: งานปกติ / SO Lot (จ่ายทันที, กันสำรอง, ส่วนที่ไม่จ่าย)
    ชื่อแถวห้ามมีคำว่า Gross/ขั้นต้น/สุทธิ/Net/3% — หน้ายืนยันจ่ายเงินค้นหายอดด้วยคำเหล่านี้"""
    normal = float(calculated_commission) - float(commission_project)
    lot_now = max(float(lot_pay_now) - normal, 0.0)
    forfeited = float(commission_project) - lot_now - float(lot_reserve)
    if abs(forfeited) < 0.005:
        forfeited = 0.0
    desc = [
        "ค่าคอมงานปกติ (SO ทั่วไป ไม่ใช่ Lot — หลังหักค่าดำเนินการ/ค่านายหน้า)",
        "ค่าคอมจาก SO Lot ของโปรเจกต์ (ทั้งก้อน)",
        "     ↳ จ่ายทันทีรอบนี้ (Lot)",
        "     ↳ กันสำรอง (Reserve) — รอ GP True-Up",
    ]
    val = [normal, float(commission_project), lot_now, float(lot_reserve)]
    if forfeited > 0:
        desc.append("     ↳ ส่วนที่ไม่จ่าย (โปรเจกต์ปิดแล้ว GP ต่ำกว่าเกณฑ์)")
        val.append(forfeited)
    desc.append("🏗️ ยอดค่าคอมจ่ายรอบนี้ (งานปกติ + Lot ที่จ่ายทันที)")
    val.append(float(lot_pay_now))
    return desc, val



def apply_project_lot_reserve_split(calculated_commission, comm_df, lot_commission_override=None):
    """
    งานโครงการ (Multi-Lot Project) — นโยบาย POL-KPI-PROJECT-001:
    ยอดคอมมิชชั่นที่มาจาก SO ที่เป็น Lot ของโครงการ (คอลัมน์ comm_df['is_project_lot'] == True,
    ซึ่งผู้เรียก (hr_screen.py) ต้องกรองมาแล้วว่าเป็น Lot ที่ครบ 3 เงื่อนไขเท่านั้น — Lot ที่ยังไม่ครบ
    ต้องถูกตัดออกจาก comm_df ไปก่อนเรียกฟังก์ชันนี้ เพราะยังไม่นับ KPI/Commission เลยตามนโยบาย)
    ต้องแบ่งจ่ายทันที 50% ที่เหลือกันไว้เป็น Commission Reserve รอ GP True-Up ตอนโปรเจกต์ปิด
    ส่วนคอมมิชชั่นจากยอดขายปกติจ่ายเต็ม 100% เหมือนเดิม

    🔥 [แก้ไขตาม PM] เดิม Commission_Project = calculated_commission × (LotSales / TotalSales)
    ใช้ "เรทเฉลี่ยรวมทั้งเดือน" (ผสม Normal-rate กับ Below-rate ของทุก SO ปนกัน) มาคิดกับ Lot
    ทำให้ Lot ได้ค่าคอมฯ ผิดเพี้ยนจาก margin ของตัวเองจริงๆ — PM แก้เป็น: Lot ต้องคิดด้วยเรทของ
    เกณฑ์ (Normal/Below) ที่ margin ของ Lot นั้นเข้าเกณฑ์เองเท่านั้น ไม่ปนกับ SO อื่น
    ผู้เรียก (แต่ละ Plan) ต้องคำนวณ lot_commission_override เอง (ผลรวมค่าคอมฯ ของ Lot ทุกตัว
    โดยใช้เรทของ tier ที่ Lot นั้นๆ เข้าเกณฑ์จริง) แล้วส่งเข้ามาแทนการปล่อยให้ฟังก์ชันนี้เฉลี่ยเอง
    ถ้าไม่ส่งมา (None) จะ fallback ไปใช้สูตรเฉลี่ยแบบเดิม (เผื่อ Plan ที่ยังไม่ได้ปรับปรุงตาม)

        Commission_Project = lot_commission_override  (หรือ calculated_commission × LotSales/TotalSales ถ้าไม่ส่งมา)
        Pay_Now  = (calculated_commission - Commission_Project) + Commission_Project × 0.50
        Reserve  = Commission_Project × 0.50
    คืนค่า (pay_now, reserve, has_project_lot, commission_project) — ถ้าไม่มี Lot เลยในงวดนี้
    pay_now = calculated_commission, reserve = 0, commission_project = 0
    (commission_project = ส่วนแบ่งคอมฯ ทั้งก้อนที่มาจาก Lot ทั้งหมดในงวดนี้ ก่อนแบ่งจ่ายทันที/กันสำรอง
    — คืนออกมาตรงๆ เพื่อให้หน้าจอ (hr_screen.py) แสดงตารางแยกราย SO ได้ถูก โดยไม่ต้องเดากลับจาก
    reserve×2 ซึ่งผิดพลาดได้เมื่อมี Lot จากโปรเจกต์ที่ปิดแล้วปนอยู่ (reserve ส่วนนั้น = 0 เสมอ))
    """
    if 'is_project_lot' not in comm_df.columns or comm_df.empty:
        return calculated_commission, 0.0, False, 0.0

    total_sales = comm_df['sales_service_amount'].sum()
    lot_mask = comm_df['is_project_lot'] == True
    lot_sales = comm_df.loc[lot_mask, 'sales_service_amount'].sum()

    if total_sales <= 0 or lot_sales <= 0:
        return calculated_commission, 0.0, False, 0.0

    if lot_commission_override is not None:
        commission_project = float(lot_commission_override)
    else:
        commission_project = calculated_commission * (lot_sales / total_sales)
    commission_normal = calculated_commission - commission_project

    # 🟢 [แก้ไข] Lot ที่ "โปรเจกต์แม่ปิดไปแล้ว" (มีผลตัดสิน GP True-Up แน่นอนแล้ว) แต่ตัว Lot เอง
    # เพิ่งเข้ารอบคำนวณค่าคอมเป็นครั้งแรก (เช่น HR Verify ช้ากว่า Lot อื่นในโปรเจกต์เดียวกัน) ไม่ต้อง
    # กันสำรอง 50% รอตัดสินซ้ำอีกรอบ — จ่ายตามอัตราที่โปรเจกต์ตัดสินไปแล้วทันที (100% ถ้า GP>=15%,
    # ตามสัดส่วนถ้า GP 7.5-15%, หรือริบทั้งหมดถ้า GP<7.5% — เหมือนที่ Lot อื่นในโปรเจกต์เดียวกันได้รับ)
    lot_rows = comm_df.loc[lot_mask]
    is_closed = lot_rows['project_closed'] if 'project_closed' in lot_rows.columns else pd.Series(False, index=lot_rows.index)
    closed_sales = lot_rows.loc[is_closed, 'sales_service_amount'].sum()

    if closed_sales > 0 and lot_sales > 0:
        open_sales = lot_sales - closed_sales
        commission_project_closed = commission_project * (closed_sales / lot_sales)
        commission_project_open = commission_project - commission_project_closed

        closed_rows = lot_rows.loc[is_closed]
        released_total = 0.0
        for _, r in closed_rows.iterrows():
            row_sales = float(r.get('sales_service_amount', 0) or 0)
            row_share = commission_project_closed * (row_sales / closed_sales) if closed_sales else 0.0
            ratio = calculate_reserve_release_ratio(float(r.get('project_final_gp_pct', 0) or 0))
            released_total += row_share * ratio

        pay_now = commission_normal + (commission_project_open * 0.5) + released_total
        reserve = commission_project_open * 0.5
        return pay_now, reserve, True, commission_project

    pay_now = commission_normal + (commission_project * 0.5)
    reserve = commission_project * 0.5

    return pay_now, reserve, True, commission_project


# ตั้งแต่รอบค่าคอม พ.ย. 2569 (ค.ศ. 2026-11) เป็นต้นไป ส่วนเกินค่าส่ง/ค่าย้าย (ต้นทุน > ที่เก็บลูกค้า) และค่าตัด/เจาะ
# (PO > SO) ถูกหักที่ "ยอดขาย" แทนการหักที่กำไร ตามมติกรรมการ — เดิมหักกำไรทำให้ Margin ลดแต่ Plan B ที่คิดค่าคอม
# จากยอดขายยังได้ค่าคอมเต็ม กำไรสุทธิเท่าเดิมทั้ง 2 วิธี แต่ยอดขาย (ตัวหาร Margin / ฐานค่าคอม / ยอดนับเป้า KPI) ลดลง
EXCESS_FROM_SALES_START = (2026, 11)  # (ปี ค.ศ., เดือน) — เริ่มใช้ตั้งแต่รอบ พ.ย. 2569 (รอบนี้ยังไม่มีการจ่ายค่าคอม)


def excess_deducts_from_sales(period):
    """period = (ปี ค.ศ., เดือน) ของรอบค่าคอม — None (ไม่ระบุรอบ) = ใช้วิธีเดิม (หักกำไร)"""
    if not period:
        return False
    try:
        return (int(period[0]), int(period[1])) >= EXCESS_FROM_SALES_START
    except (TypeError, ValueError, IndexError):
        return False


# ตั้งแต่รอบ พ.ย. 2569 ค่านายหน้า (VAT = รวม VAT 7%, CASH = เต็มจำนวน) หักจาก "กำไร" ราย SO (PM/กรรมการ)
# และเลิกหักค่านายหน้าตอนคิดค่าคอมรวมแบบเดิม ไม่งั้นหัก 2 ครั้ง ; รอบก่อนหน้าคิดแบบเดิม
BROKERAGE_FROM_PROFIT_START = (2026, 11)


def brokerage_deducts_from_profit(period):
    if not period:
        return False
    try:
        return (int(period[0]), int(period[1])) >= BROKERAGE_FROM_PROFIT_START
    except (TypeError, ValueError, IndexError):
        return False


def brokerage_cost(df):
    """ค่านายหน้าที่เป็นต้นทุนของแต่ละ SO ; ไม่ระบุตัวเลือก = VAT"""
    fee = pd.to_numeric(df['brokerage_fee'], errors='coerce').fillna(0)
    option = (df['brokerage_vat_option'] if 'brokerage_vat_option' in df.columns
              else pd.Series('VAT', index=df.index))
    is_cash = option.fillna('VAT').astype(str).str.strip().str.upper().isin(['CASH', 'NO VAT'])
    return fee.where(is_cash, fee * 1.07).round(2)


_EXCESS_SRC_COLS = ['sales_before_excess', 'excess_deducted_from_sales']
_EXCESS_LABELS = {
    'sales_before_excess': 'ยอดขายก่อนหัก',
    'excess_deducted_from_sales': 'หักส่วนเกินค่าส่ง/ค่าตัด (จากยอดขาย)',
}


def _excess_cols(src_df):
    """คอลัมน์แสดงวิธีคิดใหม่ (หักที่ยอดขาย) — มีเฉพาะรอบที่ใช้กฎใหม่ (ตั้งแต่ พ.ย. 2026)"""
    return [c for c in _EXCESS_SRC_COLS if c in src_df.columns]


def _place_excess_cols(bd_df, sales_label):
    """ย้ายคอลัมน์ 'ยอดขายก่อนหัก' และ 'หักส่วนเกิน...' ไปไว้ถัดจากคอลัมน์ยอดขาย ให้อ่านต่อกันเป็นวิธีคิด"""
    extra = [_EXCESS_LABELS[c] for c in _EXCESS_SRC_COLS if _EXCESS_LABELS[c] in bd_df.columns]
    if not extra or sales_label not in bd_df.columns:
        return bd_df
    cols = [c for c in bd_df.columns if c not in extra]
    i = cols.index(sales_label)
    # ลำดับที่อ่าน: ยอดขายก่อนหัก → หักส่วนเกิน → ยอดขาย (หลังหัก)
    return bd_df[cols[:i] + extra + cols[i:]]


def _excess_debug_rows(df, label_key, label_val):
    """แถวอธิบายในหน้า "ขั้นตอนการคำนวณ": ยอดขายก่อนหัก → ส่วนเกินที่หัก → (ยอดขายหลังหักคือบรรทัดยอดขายรวมที่ตามมา)
    มีเฉพาะรอบที่ใช้กฎใหม่ (ตั้งแต่ พ.ย. 2026)"""
    rows = []
    if 'brokerage_deducted' in df.columns and float(df['brokerage_deducted'].sum()) > 0:
        rows.append({label_key: "ค่านายหน้า (VAT = รวม VAT) หักจากกำไรของ SO แล้ว",
                     label_val: f"{float(df['brokerage_deducted'].sum()):,.2f}"})
    if 'sales_before_excess' not in df.columns or 'excess_deducted_from_sales' not in df.columns:
        return rows
    before = float(pd.to_numeric(df['sales_before_excess'], errors='coerce').fillna(0).sum())
    excess = float(pd.to_numeric(df['excess_deducted_from_sales'], errors='coerce').fillna(0).sum())
    return rows + [
        {label_key: "ยอดขายรวมก่อนหัก (ยอดขายจริงของ SO)", label_val: f"{before:,.2f}"},
        {label_key: "(-) หักส่วนเกินค่าส่ง/ค่าตัด-เจาะ (PO > SO) ออกจากยอดขาย", label_val: f"{excess:,.2f}"},
    ]


def calculate_monthly_commission(plan_name, comm_df, sales_target=0, operating_fee=None,
                                 additional_deductions=None, incentives=None,
                                 min_sales_target=500000, period=None):
    """
    Calculates the monthly commission based on the specified plan.
    (Updated: Correct Mapping for Relocation Cost from Delivery Note)
    period = (ปี ค.ศ., เดือน) ของรอบค่าคอม ใช้ตัดสินว่าส่วนเกินค่าส่ง/ค่าตัดหักที่ยอดขาย (ตั้งแต่ พ.ย. 2026) หรือหักกำไร (เดิม)
    """
    total_brokerage_fee = 0.0
    excess_from_sales = excess_deducts_from_sales(period)
    brokerage_from_profit = brokerage_deducts_from_profit(period)

    # --- เตรียมตัวแปรสำหรับสรุปผลสุดท้าย (Incentive/Deduction) ---
    if incentives is None: incentives = {}
    total_incentives = sum(incentives.values())
    
    if additional_deductions is None: additional_deductions = {}
    total_additional_deductions = sum(additional_deductions.values())

    def prepare_and_calculate_profit(df):
        # 1. Fill NA ให้ครบทุกฟิลด์
        cols_to_fix = [
            'sales_service_amount', 'final_cost_amount', 'giveaways', 'brokerage_fee',
            'difference_amount', 'payment_before_vat', 'payment_no_vat',
            'shipping_cost', 'relocation_cost', 'so_cutting_rev', 'so_service_rev',
            'shipping_to_site_cost', 'shipping_to_stock_cost', 'po_cutting_cost', 'po_service_cost',
            # ค่าตัด/เจาะ reconciliation columns
            'cutting_drilling_fee',
            'po_cutting_vat_cost', 'po_cutting_cash_cost', 'po_cutting_item_cost',
            # ค่าขนส่งที่จัดซื้อลงเป็นรายการสินค้า (รหัส EXP-0006, EXP-0174)
            'po_transport_item_cost',
        ]
        
        for col in cols_to_fix:
            if col not in df.columns: df[col] = 0.0
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0)

        # 2. จัดการ Multiplier
        if 'cost_multiplier' in df.columns and not df['cost_multiplier'].isnull().all():
             df['cost_multiplier'] = pd.to_numeric(df['cost_multiplier'], errors='coerce').fillna(1.03)
             df['cost_multiplier'] = df['cost_multiplier'].apply(lambda x: 1.03 if x < 1.01 else x)
        else:
             df['cost_multiplier'] = 1.03

        # =========================================================
        # [🔥 MATCHING LOGIC] 
        # =========================================================
        
        # --- A. คำนวณส่วนต่างค่าขนส่ง (Excess Cost) ---
        total_shipping_revenue = df['shipping_cost'] + df['relocation_cost']
        total_shipping_cost = df['shipping_to_site_cost'] + df['shipping_to_stock_cost']
        
        # Logic: ถ้าขาดทุน (ต้นทุน > รายรับ) ให้เก็บยอดขาดทุนไว้หักกำไร
        deduct_shipping_total = (total_shipping_cost - total_shipping_revenue).clip(lower=0)
        
        # บันทึกค่าลง DataFrame
        df['excess_stock_shipping'] = deduct_shipping_total
        df['excess_site_shipping'] = 0.0

        # --- A2. ค่าตัด/เจาะ Reconciliation ────────────────────────────────
        # po_cutting_cost = ค่าตัด/เจาะ PO ทั้งหมด (จาก _get_special_service_amounts รวม EXP-0079/0128)
        # so_cutting = ค่าตัด/เจาะ ที่เรียกเก็บจากลูกค้าใน SO
        # ถ้า SO >= PO → เป็น pass-through, ดึง PO cutting ออกจาก cost base (ไม่ × multiplier)
        # ถ้า SO < PO → ส่วนที่ขาด (excess) หักกำไรโดยตรง
        so_cutting = df['cutting_drilling_fee']
        po_cutting_total = df['po_cutting_cost']  # comprehensive total from _get_special_service_amounts

        # excess = ส่วนที่ PO มากกว่า SO → หักกำไร (ไม่ × multiplier)
        df['excess_cutting'] = (po_cutting_total - so_cutting).clip(lower=0)

        # --- B. คำนวณต้นทุนสินค้า (Main Cost Calculation) ---
        # ดึง PO cutting ออกจาก final_cost_amount ก่อนคูณ 1.03
        # (PO cutting เป็น pass-through — ถูก match กับ SO cutting แล้ว ไม่ควร × multiplier)
        po_cutting_to_remove = po_cutting_total.clip(upper=df['final_cost_amount'])
        product_cost_base = (df['final_cost_amount'] - po_cutting_to_remove).clip(lower=0)

        # ค่าขนส่งที่ลงเป็นรายการใน PO (EXP-0006 ค่าขนส่ง, EXP-0174 ขนส่งย้ายเข้าคลัง) = ค่ารถ ไม่ใช่สินค้า (ตั้งแต่รอบ พ.ย. 2569 พร้อมกฎหักส่วนเกินจากยอดขาย):
        # ออกจากต้นทุนสินค้า (ไม่ × ตัวคูณ) แล้วรวมกับค่ารถไปเทียบกับค่าส่ง/ค่าย้ายที่เก็บลูกค้า ; รอบเก่าคิดแบบเดิม
        if excess_from_sales:
            transport_item = df['po_transport_item_cost'].clip(lower=0, upper=product_cost_base)
            product_cost_base = product_cost_base - transport_item
            deduct_shipping_total = (total_shipping_cost + transport_item - total_shipping_revenue).clip(lower=0)
            df['excess_stock_shipping'] = deduct_shipping_total
        total_cost_calculated = product_cost_base * df['cost_multiplier']

        # --- C. คำนวณกำไรสุทธิ (Final Profit) ---
        # Revenue = ยอดขายสินค้า (cutting เป็น pass-through ไม่นับใน margin)
        # excess_cutting = ส่วนที่ PO cutting เกิน SO cutting → หักกำไรโดยตรง (ไม่ × multiplier)
        if excess_from_sales:
            # หักส่วนเกินที่ "ยอดขาย" (ไม่หักกำไรซ้ำ) — เก็บยอดขายเดิมไว้ใน sales_before_excess ครั้งเดียว
            # (df ถูกแก้ในที่เดิมและเรียกคำนวณซ้ำได้ ต้องไม่หักซ้ำ)
            if 'sales_before_excess' not in df.columns:
                df['sales_before_excess'] = df['sales_service_amount']
            df['excess_deducted_from_sales'] = deduct_shipping_total + df['excess_cutting']
            df['sales_service_amount'] = df['sales_before_excess'] - df['excess_deducted_from_sales']
            df['profit'] = (df['sales_service_amount'] - total_cost_calculated) + df['difference_amount']
        else:
            df['profit'] = (df['sales_service_amount'] - total_cost_calculated) \
                            + df['difference_amount'] \
                            - deduct_shipping_total \
                            - df['excess_cutting']

        # ค่านายหน้าเป็นต้นทุนของ SO (คิดกำไรใหม่จากต้นทางทุกครั้ง เรียกซ้ำได้ไม่หักซ้อน)
        if brokerage_from_profit:
            df['brokerage_deducted'] = brokerage_cost(df)
            df['profit'] = df['profit'] - df['brokerage_deducted']

        df['margin'] = (df['profit'] / df['sales_service_amount'].replace(0, np.nan)) * 100
        df['margin'] = df['margin'].fillna(0)

        return df

    # ==================================================================================
    # PLAN A
    # ==================================================================================
    if plan_name == 'Plan A':
        comm_df = prepare_and_calculate_profit(comm_df)
        total_sales = comm_df['sales_service_amount'].sum()
        
        initial_commission = 0.0
        calculated_commission = 0.0
        commission_normal = 0.0
        commission_below = 0.0
        total_brokerage_fee = 0.0
        
        OPERATING_FEE = 25000.00 if operating_fee is None else operating_fee
        
        if total_sales >= min_sales_target:
            NORMAL_RATE = 0.35   
            BELOW_T_RATE = 0.175 

            normal_df = comm_df[comm_df['margin'] >= 10]
            below_df = comm_df[comm_df['margin'] < 10]

            val_normal_sales = normal_df['sales_service_amount'].sum()
            val_below_sales = below_df['sales_service_amount'].sum()
            
            commission_normal = normal_df['profit'].sum() * NORMAL_RATE
            commission_below = below_df['profit'].sum() * BELOW_T_RATE
            initial_commission = commission_normal + commission_below
            
            brokerage = pd.to_numeric(comm_df['brokerage_fee'], errors='coerce').fillna(0)
            total_brokerage_fee = 0.0 if brokerage_from_profit else brokerage.sum()
            
            calculated_commission = max(0, initial_commission - total_brokerage_fee - OPERATING_FEE)

            conditions = [comm_df['margin'] >= 10, comm_df['margin'] < 10]
            choices_commission = [comm_df['profit'] * NORMAL_RATE, comm_df['profit'] * BELOW_T_RATE]
            comm_df['commission_amount'] = np.select(conditions, choices_commission, default=0)
        else:
            val_normal_sales = 0.0
            val_below_sales = 0.0
            comm_df['commission_amount'] = 0.0
            initial_commission = 0.0
            calculated_commission = 0.0

        # งานโครงการ (Multi-Lot Project) — ต้องแบ่ง Pay Now/Reserve ก่อนคิดภาษี/ยอดโอนสุทธิ
        # เพราะยอดที่โอนจริงงวดนี้ต้องเป็นแค่ Pay Now เท่านั้น ส่วน Reserve ยังไม่จ่าย รอ GP True-Up
        # [แก้ไขตาม PM] Plan A คำนวณ commission_amount ต่อแถว (SO) ไว้ถูกต้องอยู่แล้ว (แยก NORMAL_RATE/
        # BELOW_T_RATE ตาม margin ของ SO นั้นเองเป๊ะ ไม่ปนกัน) — เอาผลรวมของแถวที่เป็น Lot มาใช้ตรงๆ
        # เป็น commission_project แทนการเฉลี่ยตามสัดส่วนยอดขายกับคอมฯ รวมทั้งก้อนแบบเดิม
        _lot_mask_a = comm_df.get('is_project_lot')
        if _lot_mask_a is not None:
            _lot_mask_a = _lot_mask_a.fillna(False).astype(bool)
            lot_commission_override_a = comm_df.loc[_lot_mask_a, 'commission_amount'].sum() if _lot_mask_a.any() else None
        else:
            lot_commission_override_a = None
        lot_pay_now, lot_reserve, has_project_lot, lot_commission_project = apply_project_lot_reserve_split(
            calculated_commission, comm_df, lot_commission_override_a)
        payout_base_commission = lot_pay_now if has_project_lot else calculated_commission

        gross_commission = payout_base_commission + total_incentives
        pre_tax_commission = gross_commission - total_additional_deductions
        withholding_tax = pre_tax_commission * 0.03
        net_commission = pre_tax_commission - withholding_tax

        kpi_percent = (total_sales / sales_target * 100) if sales_target > 0 else 0.0

        debug_info = []
        debug_info.append({"รายการ": "## 1. ข้อมูลภาพรวม (Plan A)", "ค่า": ""})
        debug_info.extend(_excess_debug_rows(comm_df, "รายการ", "ค่า"))
        debug_info.append({"รายการ": "ยอดขายรวม (หลังหัก)" if 'sales_before_excess' in comm_df.columns else "ยอดขายรวม (ทั้งหมด)", "ค่า": f"{total_sales:,.2f}"})
        
        debug_info.append({"รายการ": "เป้าหมายการขาย (KPI Target)", "ค่า": f"{sales_target:,.2f}"})
        if sales_target > 0:
            debug_info.append({"รายการ": "KPI Achievement", "ค่า": f"{kpi_percent:,.2f}%"})
        else:
            debug_info.append({"รายการ": "KPI Achievement", "ค่า": "(ไม่มีเป้า KPI)"})

        debug_info.append({"รายการ": "---", "ค่า": "---"})
        
        debug_info.append({"รายการ": "ยอดขายขั้นต่ำ (เงื่อนไขรับค่าคอม)", "ค่า": f"{min_sales_target:,.2f}"})
        
        if total_sales >= min_sales_target:
            debug_info.append({"รายการ": "สถานะยอดขายขั้นต่ำ", "ค่า": "✅ ผ่านเกณฑ์"})
            
            debug_info.append({"รายการ": "---", "ค่า": "---"})
            debug_info.append({"รายการ": "## 2. การคำนวณจากกำไร (Profit-based)", "ค่า": ""})
            debug_info.append({"รายการ": "ยอดขาย Normal (Margin >= 10%)", "ค่า": f"{val_normal_sales:,.2f}"})
            debug_info.append({"รายการ": "> ได้ค่าคอมฯ (35% ของกำไร)", "ค่า": f"{commission_normal:,.2f}"})
            debug_info.extend(_lot_split_debug_rows(normal_df, NORMAL_RATE))
            debug_info.append({"รายการ": "ยอดขาย Below Tier (Margin < 10%)", "ค่า": f"{val_below_sales:,.2f}"})
            debug_info.append({"รายการ": "> ได้ค่าคอมฯ (17.5% ของกำไร)", "ค่า": f"{commission_below:,.2f}"})
            debug_info.extend(_lot_split_debug_rows(below_df, BELOW_T_RATE))
            debug_info.append({"รายการ": "รวมยอดคอมมิชชั่นขั้นต้น (ก่อนหักค่าใช้จ่าย)", "ค่า": f"{initial_commission:,.2f}"})

            debug_info.append({"รายการ": "---", "ค่า": "---"})
            debug_info.append({"รายการ": "## 3. หักค่าใช้จ่ายและค่าดำเนินการ", "ค่า": ""})
            debug_info.append({"รายการ": "(-) หัก ค่านายหน้า (Brokerage Fee)", "ค่า": f"{total_brokerage_fee:,.2f}"})
            debug_info.append({"รายการ": "(-) หัก ค่าดำเนินการ (Operating Fee)", "ค่า": f"{OPERATING_FEE:,.2f}"})
            debug_info.append({"รายการ": "ยอดรวมค่าคอมที่คำนวณได้ (ไม่ติดลบ)", "ค่า": f"{calculated_commission:,.2f}"})
        else:
            debug_info.append({"รายการ": "สถานะยอดขายขั้นต่ำ", "ค่า": "❌ ไม่ผ่านเกณฑ์ (ยอดขายไม่ถึงขั้นต่ำ)"})
            debug_info.append({"รายการ": "รวมคอมมิชชั่น", "ค่า": "0.00"})

        debug_info.append({"รายการ": "---", "ค่า": "---"})
        debug_info.append({"รายการ": "## 4. สรุปยอดสุทธิ", "ค่า": ""})
        debug_info.append({"รายการ": "คอมมิชชั่นที่คำนวณได้รวม (ก่อนแบ่ง Lot)", "ค่า": f"{calculated_commission:,.2f}"})

        if has_project_lot:
            _d, _v = build_lot_summary_rows(calculated_commission, lot_commission_project, lot_pay_now, lot_reserve)
            for _desc, _val in zip(_d, _v):
                debug_info.append({"รายการ": _desc, "ค่า": f"{_val:,.2f}"})

        for k, v in incentives.items():
            debug_info.append({"รายการ": f"(+) {k}", "ค่า": f"{v:,.2f}"})

        debug_info.append({"รายการ": "ยอดคอมมิชชั่นขั้นต้น (Gross)", "ค่า": f"{gross_commission:,.2f}"})

        for k, v in additional_deductions.items():
            debug_info.append({"รายการ": f"(-) {k}", "ค่า": f"{v:,.2f}"})

        debug_info.append({"รายการ": "ยอดก่อนหักภาษี", "ค่า": f"{pre_tax_commission:,.2f}"})
        debug_info.append({"รายการ": "(-) ภาษีหัก ณ ที่จ่าย (3%)", "ค่า": f"{withholding_tax:,.2f}"})
        debug_info.append({"รายการ": "ยอดโอนสุทธิ (Net)", "ค่า": f"{net_commission:,.2f}"})

        debug_df_output = pd.DataFrame(debug_info)

        so_breakdown_df = comm_df[[
            'so_number', 'sales_service_amount', 'final_cost_amount', 
            'shipping_to_stock_cost', 'shipping_to_site_cost', 
            'profit', 'margin', 'commission_amount', 'cost_multiplier'
        ] + _excess_cols(comm_df)].copy()
        
        so_breakdown_df['Status'] = np.where(so_breakdown_df['margin'] >= 10, 'Normal (>=10%)', 'Below Tier (<10%)')
        
        # 🔥 แก้บัก SO Number ตรงนี้: จัดเรียงก่อนเปลี่ยนชื่อ!
        so_breakdown_df.sort_values(by='so_number', ascending=True, inplace=True)
        so_breakdown_df.reset_index(drop=True, inplace=True)

        so_breakdown_df.rename(columns={
            'so_number': 'SO Number',
            'sales_service_amount': 'ยอดขาย', 
            'final_cost_amount': 'ต้นทุนสินค้า', 
            'shipping_to_stock_cost': 'ค่าย้าย(Stock)',
            'shipping_to_site_cost': 'ค่ารถ(Site)',
            'profit': 'กำไรสุทธิ', 
            'margin': 'Margin (%)', 
            'commission_amount': 'ค่าคอมฯ (ก่อนหัก)',
            **_EXCESS_LABELS
        }, inplace=True)
        so_breakdown_df = _place_excess_cols(so_breakdown_df, 'ยอดขาย')
        
        summary_desc = [
            "ยอดขาย Normal", "ยอดขาย Below Tier", "รวมยอดคอมมิชชั่นจาก Profit",
            "(-) หัก ค่านายหน้า (Brokerage)", "(-) หัก ค่าดำเนินการ (Operating Fee)",
            "ยอดรวมค่าคอมที่คำนวณได้"
        ]
        summary_val = [
            val_normal_sales, val_below_sales, initial_commission,
            total_brokerage_fee, OPERATING_FEE, calculated_commission
        ]

        if has_project_lot:
            _d, _v = build_lot_summary_rows(calculated_commission, lot_commission_project, lot_pay_now, lot_reserve)
            summary_desc.extend(_d)
            summary_val.extend(_v)

        for k, v in incentives.items(): summary_desc.append(f"(+) {k}"); summary_val.append(v)
        summary_desc.append("ยอดคอมมิชชั่นขั้นต้น (Gross)"); summary_val.append(gross_commission)
        for k, v in additional_deductions.items(): summary_desc.append(f"(-) {k}"); summary_val.append(v)

        summary_desc.extend(["ยอดคอมมิชชั่นก่อนหักภาษี", "(-) หัก ณ ที่จ่าย 3%", "ยอดสรุปคอมหลังหัก ณ ที่จ่าย"])
        summary_val.extend([pre_tax_commission, withholding_tax, net_commission])

        return {
            'type': 'summary_plan_a',
            'summary': pd.DataFrame({'description': summary_desc, 'value': summary_val}),
            'final_commission': calculated_commission,
            'commission_pay_now': lot_pay_now,
            'commission_reserve': lot_reserve,
            'commission_project': lot_commission_project,
            'has_project_lot': has_project_lot,
            'so_breakdown_df': so_breakdown_df,
            'debug_df': debug_df_output 
        }

    # ==================================================================================
    # PLAN B
    # ==================================================================================
    elif plan_name == 'Plan B':
        if comm_df.empty: 
            return {'type': 'summary_other', 'data': pd.DataFrame({'description': ["ยอดรวม"], 'value': [0.0]})}
        
        comm_df = prepare_and_calculate_profit(comm_df)

        if 'po_number' not in comm_df.columns: 
            comm_df['po_number'] = comm_df['so_number']
        
        agg_rules = {
            'sales_service_amount': 'sum',
            'giveaways': 'sum',
            'brokerage_fee': 'sum',
            'difference_amount': 'sum',
            'final_cost_amount': 'sum',
            'cost_multiplier': 'first',
            'so_number': lambda x: ', '.join(sorted(set(str(v) for v in x))),
            'profit': 'sum',
            'po_cutting_cost': 'sum',
            'po_service_cost': 'sum',
            'shipping_to_stock_cost': 'sum',
            'shipping_to_site_cost': 'sum',
            'relocation_cost': 'sum',
            'shipping_cost': 'sum',
            'excess_site_shipping': 'sum',
            'excess_stock_shipping': 'sum',
            'excess_cutting': 'sum',          # ค่าตัด/เจาะ excess
            'is_project_lot': 'max',          # ถ้ามีแถวไหนใน po_number กลุ่มนี้เป็น Lot ให้ทั้งกลุ่มเป็น Lot
            'sales_before_excess': 'sum',     # วิธีคิดใหม่ (หักที่ยอดขาย) — มีเฉพาะรอบ พ.ย. 2026 เป็นต้นไป
            'excess_deducted_from_sales': 'sum',
        }

        valid_agg_rules = {k: v for k, v in agg_rules.items() if k in comm_df.columns}
        po_grouped_df = comm_df.groupby('po_number').agg(valid_agg_rules).reset_index()

        po_grouped_df['margin'] = (po_grouped_df['profit'] / po_grouped_df['sales_service_amount'].replace(0, np.nan)) * 100    
        po_grouped_df['margin'] = po_grouped_df['margin'].fillna(0)

        standard_margin_df = po_grouped_df[po_grouped_df['margin'] >= 10]
        below_tier1_df = po_grouped_df[(po_grouped_df['margin'] >= 7.99) & (po_grouped_df['margin'] < 10)]
        below_tier2_df = po_grouped_df[po_grouped_df['margin'] < 7.99]
        
        total_standard_sales = standard_margin_df['sales_service_amount'].sum()
        total_below_tier1_sales = below_tier1_df['sales_service_amount'].sum()
        total_below_tier2_sales = below_tier2_df['sales_service_amount'].sum()
        total_monthly_sales = total_standard_sales + total_below_tier1_sales + total_below_tier2_sales
        
        commission_below_t1 = total_below_tier1_sales * 0.0063
        commission_below_t2 = total_below_tier2_sales * 0.0050
        below_tier_commission = commission_below_t1 + commission_below_t2

        total_brokerage_fee = 0.0 if brokerage_from_profit else po_grouped_df['brokerage_fee'].sum()
        OPERATING_FEE = 100000.00 if operating_fee is None else operating_fee
        commission_base = max(0, total_standard_sales - total_brokerage_fee - OPERATING_FEE)
        
        t1, t2, t3, tier_commission, calculated_commission = 0, 0, 0, 0, 0

        if total_monthly_sales >= min_sales_target:
            remaining_base = commission_base
            
            amount_in_t1 = min(remaining_base, 1000000)
            t1 = amount_in_t1 * 0.0125
            remaining_base -= amount_in_t1
            
            if remaining_base > 0:
                amount_in_t2 = min(remaining_base, 1000000)
                t2 = amount_in_t2 * 0.0175
                remaining_base -= amount_in_t2
            
            if remaining_base > 0:
                t3 = remaining_base * 0.0225
            
            tier_commission = t1 + t2 + t3
            calculated_commission = tier_commission + below_tier_commission
        else:
            calculated_commission = 0.0

        commission_base_normal = commission_base

        # งานโครงการ (Multi-Lot Project) — ต้องแบ่ง Pay Now/Reserve ก่อนคิดภาษี/ยอดโอนสุทธิ
        # เพราะยอดที่โอนจริงงวดนี้ต้องเป็นแค่ Pay Now เท่านั้น ส่วน Reserve ยังไม่จ่าย รอ GP True-Up
        # [แก้ไขตาม PM] เดิมเอาคอมฯ รวมทั้งเดือน (ผสม Normal+Below ปนกัน) มาเฉลี่ยตามสัดส่วนยอดขาย Lot
        # — ทำให้ Lot ได้เรทเฉลี่ยรวม ไม่ตรงกับ margin ของตัวเอง แก้เป็น: ดู margin ของ Lot (ที่ระดับ
        # po_number group เดียวกับที่ใช้แบ่ง tier จริงด้านบน) แล้วคูณด้วยเรทของ tier นั้นตรงๆ
        # (Below ใช้เรทคงที่ 0.63%/0.50% อยู่แล้วไม่มีปัญหา ส่วน Normal ใช้ "เรทเฉลี่ยของ Normal tier
        # เท่านั้น" เพราะ Tier 1/2/3 ของ Normal เป็นแบบ cascade ตามยอดสะสมรวม ไม่มีเรทตายตัวต่อ SO ใบเดียว
        # ให้ระบุตรงๆ ได้ — แต่อย่างน้อยก็ไม่ปนกับ Below แล้ว)
        # 🔥 แก้บักที่พลาดไปตอนแรก: หารด้วย total_standard_sales (ยอดขาย Normal ก่อนหักอะไรเลย) ทำให้
        # ค่า Operating Fee/ค่านายหน้าที่หักออกไปแล้วครั้งเดียวตอนคิดคอมฯ รวม ถูกเจือปนกลับเข้ามาเป็น
        # ส่วนหนึ่งของ "เรท" ด้วย เรทเลยต่ำกว่าที่ควรจะเป็น (เช่น ได้ 1.09% ทั้งที่ควรเป็น 1.25% เป๊ะ
        # เมื่อยอดขาย Normal ทั้งหมดอยู่ใน Tier 1 ล้วนๆ) ต้องหารด้วย commission_base (ฐานหลังหัก
        # Operating Fee/ค่านายหน้าแล้ว ซึ่งเป็นฐานที่ทำให้เกิด tier_commission จริงๆ) ถึงจะได้เรทที่ตรง
        # กับเรทของ tier นั้นเป๊ะ (ยืนยันแล้ว: 8,685.44/694,835.40 = 1.25% ตรงเป๊ะเมื่อ commission_base
        # อยู่ใน Tier 1 ล้วน)
        lot_commission_override_b = None
        if 'is_project_lot' in po_grouped_df.columns:
            lot_groups_b = po_grouped_df[po_grouped_df['is_project_lot'] == True]
            if not lot_groups_b.empty:
                effective_normal_rate_b = (tier_commission / commission_base) if commission_base > 0 else 0.0
                _lot_sum_b = 0.0
                for _, _r in lot_groups_b.iterrows():
                    _m = _r['margin']
                    _s = _r['sales_service_amount']
                    if _m >= 10:
                        _lot_sum_b += _s * effective_normal_rate_b
                    elif _m >= 7.99:
                        _lot_sum_b += _s * 0.0063
                    else:
                        _lot_sum_b += _s * 0.0050
                lot_commission_override_b = _lot_sum_b
        lot_pay_now, lot_reserve, has_project_lot, lot_commission_project = apply_project_lot_reserve_split(
            calculated_commission, comm_df, lot_commission_override_b)
        payout_base_commission = lot_pay_now if has_project_lot else calculated_commission

        gross_commission = payout_base_commission + total_incentives
        pre_tax_commission = gross_commission - total_additional_deductions
        withholding_tax = pre_tax_commission * 0.03
        net_commission = pre_tax_commission - withholding_tax

        kpi_percent = (total_monthly_sales / sales_target * 100) if sales_target > 0 else 0.0

        debug_info = []
        debug_info.append({"รายการ": "## 1. ข้อมูลภาพรวม (Plan B)", "ค่า": ""})
        debug_info.extend(_excess_debug_rows(comm_df, "รายการ", "ค่า"))
        debug_info.append({"รายการ": "ยอดขายรวม (หลังหัก)" if 'sales_before_excess' in comm_df.columns else "ยอดขายรวม (ทั้งหมด)", "ค่า": f"{total_monthly_sales:,.2f}"})
        
        debug_info.append({"รายการ": "เป้าหมายการขาย (KPI Target)", "ค่า": f"{sales_target:,.2f}"})
        if sales_target > 0:
            debug_info.append({"รายการ": "KPI Achievement", "ค่า": f"{kpi_percent:,.2f}%"})
        else:
            debug_info.append({"รายการ": "KPI Achievement", "ค่า": "(ไม่มีเป้า KPI)"})

        debug_info.append({"รายการ": "---", "ค่า": "---"})
        
        debug_info.append({"รายการ": "ยอดขายขั้นต่ำ (เงื่อนไขรับค่าคอม)", "ค่า": f"{min_sales_target:,.2f}"})
        
        if total_monthly_sales >= min_sales_target:
            debug_info.append({"รายการ": "สถานะยอดขายขั้นต่ำ", "ค่า": "✅ ผ่านเกณฑ์"})
            
            debug_info.append({"รายการ": "---", "ค่า": "---"})
            debug_info.append({"รายการ": "## 2. การคำนวณ Normal Tier (Margin >= 10%)", "ค่า": ""})
            debug_info.append({"รายการ": "ยอดขาย Normal", "ค่า": f"{total_standard_sales:,.2f}"})
            debug_info.append({"รายการ": "(-) ค่านายหน้า", "ค่า": f"{total_brokerage_fee:,.2f}"})
            debug_info.append({"รายการ": "(-) ค่าดำเนินการ (Operating Fee)", "ค่า": f"{OPERATING_FEE:,.2f}"})
            debug_info.append({"รายการ": "ฐานการคำนวณ Normal", "ค่า": f"{commission_base:,.2f}"})
            debug_info.append({"รายการ": "> Tier 1 (0-1M) 1.25%", "ค่า": f"{t1:,.2f}"})
            debug_info.append({"รายการ": "> Tier 2 (1-2M) 1.75%", "ค่า": f"{t2:,.2f}"})
            debug_info.append({"รายการ": "> Tier 3 (>2M) 2.25%", "ค่า": f"{t3:,.2f}"})
            debug_info.append({"รายการ": "รวมคอมมิชชั่น Normal", "ค่า": f"{tier_commission:,.2f}"})

            debug_info.append({"รายการ": "---", "ค่า": "---"})
            debug_info.append({"รายการ": "## 3. การคำนวณ Below Tier", "ค่า": ""})
            debug_info.append({"รายการ": "ยอดขาย Tier 2 (Margin 7.99-9.99%)", "ค่า": f"{total_below_tier1_sales:,.2f}"})
            debug_info.append({"รายการ": "ยอดขาย Tier 3 (Margin < 7.99%)", "ค่า": f"{total_below_tier2_sales:,.2f}"})
            debug_info.append({"รายการ": "> ค่าคอม Tier 2 (0.63%)", "ค่า": f"{commission_below_t1:,.2f}"})
            debug_info.append({"รายการ": "> ค่าคอม Tier 3 (0.50%)", "ค่า": f"{commission_below_t2:,.2f}"})
            debug_info.append({"รายการ": "รวมคอมมิชชั่น Below Tier", "ค่า": f"{below_tier_commission:,.2f}"})

        else:
            debug_info.append({"รายการ": "สถานะยอดขายขั้นต่ำ", "ค่า": "❌ ไม่ผ่านเกณฑ์ (ยอดขายไม่ถึงขั้นต่ำ)"})
            debug_info.append({"รายการ": "รวมคอมมิชชั่น", "ค่า": "0.00"})

        debug_info.append({"รายการ": "---", "ค่า": "---"})
        debug_info.append({"รายการ": "## 4. สรุปยอดสุทธิ", "ค่า": ""})
        debug_info.append({"รายการ": "คอมมิชชั่นที่คำนวณได้รวม (ก่อนแบ่ง Lot)", "ค่า": f"{calculated_commission:,.2f}"})

        if has_project_lot:
            _d, _v = build_lot_summary_rows(calculated_commission, lot_commission_project, lot_pay_now, lot_reserve)
            for _desc, _val in zip(_d, _v):
                debug_info.append({"รายการ": _desc, "ค่า": f"{_val:,.2f}"})

        for k, v in incentives.items():
            debug_info.append({"รายการ": f"(+) {k}", "ค่า": f"{v:,.2f}"})

        debug_info.append({"รายการ": "ยอดคอมมิชชั่นขั้นต้น (Gross)", "ค่า": f"{gross_commission:,.2f}"})

        for k, v in additional_deductions.items():
            debug_info.append({"รายการ": f"(-) {k}", "ค่า": f"{v:,.2f}"})

        debug_info.append({"รายการ": "ยอดก่อนหักภาษี", "ค่า": f"{pre_tax_commission:,.2f}"})
        debug_info.append({"รายการ": "(-) ภาษีหัก ณ ที่จ่าย (3%)", "ค่า": f"{withholding_tax:,.2f}"})
        debug_info.append({"รายการ": "ยอดโอนสุทธิ (Net)", "ค่า": f"{net_commission:,.2f}"})

        debug_df_output = pd.DataFrame(debug_info)

        summary_desc = [
            "ยอดขายรวม", "ยอดขาย Normal (Margin >= 10%)", "(-) หัก ค่าดำเนินการ (Operating Fee)",
            "ฐานคำนวณคอมฯ Normal", "ยอดรวมค่าคอมที่คำนวณได้"
        ]
        summary_val = [
            total_monthly_sales, total_standard_sales, OPERATING_FEE,
            commission_base_normal, calculated_commission
        ]

        if has_project_lot:
            _d, _v = build_lot_summary_rows(calculated_commission, lot_commission_project, lot_pay_now, lot_reserve)
            summary_desc.extend(_d)
            summary_val.extend(_v)

        for k, v in incentives.items(): summary_desc.append(f"(+) {k}"); summary_val.append(v)
        summary_desc.append("ยอดคอมมิชชั่นขั้นต้น (Gross)"); summary_val.append(gross_commission)
        for k, v in additional_deductions.items(): summary_desc.append(f"(-) {k}"); summary_val.append(v)

        summary_desc.extend(["ยอดคอมมิชชั่นก่อนหักภาษี", "(-) หัก ณ ที่จ่าย 3%", "ยอดสรุปคอมหลังหัก ณ ที่จ่าย"])
        summary_val.extend([pre_tax_commission, withholding_tax, net_commission])

        so_breakdown_df = po_grouped_df[[
            'po_number', 'so_number', 'sales_service_amount', 'final_cost_amount', 
            'po_cutting_cost', 'po_service_cost',
            'shipping_to_stock_cost', 'shipping_to_site_cost',
            'excess_stock_shipping', 'excess_site_shipping',
            'profit', 'margin', 'cost_multiplier'
        ] + _excess_cols(po_grouped_df)].copy()
        
        def assign_b_tier_status(margin):
            if margin >= 10: return 'Normal (>=10%)'
            if margin >= 7.99: return 'Below Tier (7.99-10%)'
            return 'Below Tier (<7.99%)'
            
        so_breakdown_df['Status'] = so_breakdown_df['margin'].apply(assign_b_tier_status)
        
        # 🔥 แก้บัก SO Number ตรงนี้: จัดเรียงก่อนเปลี่ยนชื่อ!
        so_breakdown_df.sort_values(by='so_number', ascending=True, inplace=True)
        so_breakdown_df.reset_index(drop=True, inplace=True)

        so_breakdown_df.rename(columns={
            'sales_service_amount': 'ยอดขายรวม',
            'final_cost_amount': 'ต้นทุนรวม',
            'po_cutting_cost': 'ทุนค่าตัด',
            'po_service_cost': 'ทุนบริการ',
            'shipping_to_stock_cost': 'ทุนเข้าStock',
            'shipping_to_site_cost': 'ทุนเข้าSite',
            'excess_stock_shipping': 'หักส่วนต่างStock',
            'excess_site_shipping': 'หักส่วนต่างSite',
            'profit': 'กำไรสุทธิ',
            'margin': 'Margin (%)',
            **_EXCESS_LABELS
        }, inplace=True)
        so_breakdown_df = _place_excess_cols(so_breakdown_df, 'ยอดขายรวม')

        return {
            'type': 'summary_other',
            'data': pd.DataFrame({'description': summary_desc, 'value': summary_val}),
            'final_commission': calculated_commission,
            'commission_pay_now': lot_pay_now,
            'commission_reserve': lot_reserve,
            'commission_project': lot_commission_project,
            'has_project_lot': has_project_lot,
            'so_breakdown_df': so_breakdown_df,
            'debug_df': debug_df_output
        }

    # ==================================================================================
    # PLAN C (Logic คล้าย Plan B)
    # ==================================================================================
    elif plan_name == 'Plan C':
        if comm_df.empty: 
            return {'type': 'summary_other', 'data': pd.DataFrame({'description': ["ยอดรวม"], 'value': [0.0]})}
        
        comm_df = prepare_and_calculate_profit(comm_df)

        tier1_df = comm_df[comm_df['margin'] >= 10]
        tier1_sales = tier1_df['sales_service_amount'].sum()
        
        tier2_df = comm_df[(comm_df['margin'] >= 7.99) & (comm_df['margin'] < 10)]
        tier2_sales = tier2_df['sales_service_amount'].sum()
        
        tier3_df = comm_df[comm_df['margin'] < 7.99]
        tier3_sales = tier3_df['sales_service_amount'].sum()
        
        total_sales = tier1_sales + tier2_sales + tier3_sales
        
        OPERATING_FEE = 100000.00 if operating_fee is None else operating_fee
        total_brokerage = 0.0 if brokerage_from_profit else comm_df['brokerage_fee'].sum()
        total_deduction = OPERATING_FEE + total_brokerage

        comm_t1, comm_t2, comm_t3, calculated_commission = 0, 0, 0, 0
        base_t1, base_t2, base_t3 = 0, 0, 0 
        
        if total_sales >= min_sales_target:
            base_t1 = max(0, tier1_sales - total_deduction)
            remaining_deduction = max(0, total_deduction - tier1_sales) 
            comm_t1 = round(base_t1 * 0.01, 2) 
            
            base_t2 = max(0, tier2_sales - remaining_deduction)
            remaining_deduction = max(0, remaining_deduction - tier2_sales) 
            comm_t2 = round(base_t2 * 0.0063, 2) 
            
            base_t3 = max(0, tier3_sales - remaining_deduction)
            comm_t3 = round(base_t3 * 0.005, 2) 
            
            calculated_commission = comm_t1 + comm_t2 + comm_t3
        else:
            calculated_commission = 0.0

        # งานโครงการ (Multi-Lot Project) — ต้องแบ่ง Pay Now/Reserve ก่อนคิดภาษี/ยอดโอนสุทธิ
        # เพราะยอดที่โอนจริงงวดนี้ต้องเป็นแค่ Pay Now เท่านั้น ส่วน Reserve ยังไม่จ่าย รอ GP True-Up
        lot_pay_now, lot_reserve, has_project_lot, lot_commission_project = apply_project_lot_reserve_split(calculated_commission, comm_df)
        payout_base_commission = lot_pay_now if has_project_lot else calculated_commission

        gross_commission = payout_base_commission + total_incentives
        pre_tax_commission = gross_commission - total_additional_deductions
        withholding_tax = pre_tax_commission * 0.03
        net_commission = pre_tax_commission - withholding_tax

        kpi_percent = (total_sales / sales_target * 100) if sales_target > 0 else 0.0

        debug_details = []
        debug_details.append({"รายการ": "## 1. ข้อมูลภาพรวม (Plan C)", "ค่า": ""})
        debug_details.extend(_excess_debug_rows(comm_df, "รายการ", "ค่า"))
        debug_details.append({"รายการ": "ยอดขายรวม (หลังหัก)" if 'sales_before_excess' in comm_df.columns else "ยอดขายรวม (ทั้งหมด)", "ค่า": f"{total_sales:,.2f}"})
        
        debug_details.append({"รายการ": "เป้าหมายการขาย (KPI Target)", "ค่า": f"{sales_target:,.2f}"})
        if sales_target > 0:
            debug_details.append({"รายการ": "KPI Achievement", "ค่า": f"{kpi_percent:,.2f}%"})
        else:
            debug_details.append({"รายการ": "KPI Achievement", "ค่า": "(ไม่มีเป้า KPI)"})

        debug_details.append({"รายการ": "---", "ค่า": "---"})
        
        debug_details.append({"รายการ": "ยอดขายขั้นต่ำ (เงื่อนไขรับค่าคอม)", "ค่า": f"{min_sales_target:,.2f}"})
        
        if total_sales >= min_sales_target:
            debug_details.append({"รายการ": "สถานะยอดขายขั้นต่ำ", "ค่า": "✅ ผ่านเกณฑ์"})
            
            debug_details.append({"รายการ": "---", "ค่า": "---"})
            debug_details.append({"รายการ": "## 2. การคำนวณคอมมิชชั่น (Waterfall Logic)", "ค่า": ""})
            debug_details.append({"รายการ": "ยอดหักรวม (ค่าดำเนินการ + นายหน้า)", "ค่า": f"{total_deduction:,.2f}"})
            
            debug_details.append({"รายการ": "ยอดขาย Tier 1 (Margin >= 10%)", "ค่า": f"{tier1_sales:,.2f}"})
            debug_details.append({"รายการ": "ฐานคำนวณ Tier 1 (หลังหัก)", "ค่า": f"{base_t1:,.2f}"})
            debug_details.append({"รายการ": "> คอมฯ Tier 1 (1.0%)", "ค่า": f"{comm_t1:,.2f}"})
            
            debug_details.append({"รายการ": "ยอดขาย Tier 2 (Margin 7.99-9.99%)", "ค่า": f"{tier2_sales:,.2f}"})
            debug_details.append({"รายการ": "ฐานคำนวณ Tier 2 (หลังหัก)", "ค่า": f"{base_t2:,.2f}"})
            debug_details.append({"รายการ": "> คอมฯ Tier 2 (0.63%)", "ค่า": f"{comm_t2:,.2f}"})
            
            debug_details.append({"รายการ": "ยอดขาย Tier 3 (Margin < 7.99%)", "ค่า": f"{tier3_sales:,.2f}"})
            debug_details.append({"รายการ": "ฐานคำนวณ Tier 3 (หลังหัก)", "ค่า": f"{base_t3:,.2f}"})
            debug_details.append({"รายการ": "> คอมฯ Tier 3 (0.50%)", "ค่า": f"{comm_t3:,.2f}"})

            debug_details.append({"รายการ": "ยอดรวมค่าคอมที่คำนวณได้", "ค่า": f"{calculated_commission:,.2f}"})
        else:
            debug_details.append({"รายการ": "สถานะยอดขายขั้นต่ำ", "ค่า": "❌ ไม่ผ่านเกณฑ์ (ยอดขายไม่ถึงขั้นต่ำ)"})
            debug_details.append({"รายการ": "รวมคอมมิชชั่น", "ค่า": "0.00"})

        debug_details.append({"รายการ": "---", "ค่า": "---"})
        debug_details.append({"รายการ": "## 3. สรุปยอดสุทธิ", "ค่า": ""})
        debug_details.append({"รายการ": "คอมมิชชั่นที่คำนวณได้รวม (ก่อนแบ่ง Lot)", "ค่า": f"{calculated_commission:,.2f}"})

        if has_project_lot:
            _d, _v = build_lot_summary_rows(calculated_commission, lot_commission_project, lot_pay_now, lot_reserve)
            for _desc, _val in zip(_d, _v):
                debug_details.append({"รายการ": _desc, "ค่า": f"{_val:,.2f}"})

        for k, v in incentives.items():
            debug_details.append({"รายการ": f"(+) {k}", "ค่า": f"{v:,.2f}"})

        debug_details.append({"รายการ": "ยอดคอมมิชชั่นขั้นต้น (Gross)", "ค่า": f"{gross_commission:,.2f}"})

        for k, v in additional_deductions.items():
            debug_details.append({"รายการ": f"(-) {k}", "ค่า": f"{v:,.2f}"})

        debug_details.append({"รายการ": "ยอดก่อนหักภาษี", "ค่า": f"{pre_tax_commission:,.2f}"})
        debug_details.append({"รายการ": "(-) ภาษีหัก ณ ที่จ่าย (3%)", "ค่า": f"{withholding_tax:,.2f}"})
        debug_details.append({"รายการ": "ยอดโอนสุทธิ (Net)", "ค่า": f"{net_commission:,.2f}"})

        summary_desc = ["ยอดขาย Tier 1", "ยอดขาย Tier 2", "ยอดขาย Tier 3", "ยอดรวมคอมที่คำนวณได้"]
        summary_val = [tier1_sales, tier2_sales, tier3_sales, calculated_commission]

        if has_project_lot:
            _d, _v = build_lot_summary_rows(calculated_commission, lot_commission_project, lot_pay_now, lot_reserve)
            summary_desc.extend(_d)
            summary_val.extend(_v)

        summary_desc.append("ยอดคอมมิชชั่นขั้นต้น (Gross Commission)"); summary_val.append(gross_commission)
        
        for k, v in additional_deductions.items():
            summary_desc.append(f"(-) หัก {k}")
            summary_val.append(v)

        summary_desc.extend(["ยอดคอมมิชชั่นก่อนหักภาษี", "(-) หัก ณ ที่จ่าย 3%", "ยอดสรุปคอมหลังหัก ณ ที่จ่าย"])
        summary_val.extend([pre_tax_commission, withholding_tax, net_commission])
        
        so_breakdown_df = comm_df[[
            'so_number', 'sales_service_amount', 'final_cost_amount', 
            'po_cutting_cost', 'po_service_cost',
            'shipping_to_stock_cost', 'shipping_to_site_cost',
            'excess_stock_shipping', 'excess_site_shipping',
            'profit', 'margin', 'cost_multiplier'
        ] + _excess_cols(comm_df)].copy()
        
        def assign_c_tier_status(margin):
            if margin >= 10: return 'Tier 1 (>=10%)'
            if margin >= 7.99: return 'Tier 2 (7.99-9.99%)'
            return 'Tier 3 (<7.99%)'
            
        so_breakdown_df['Status'] = so_breakdown_df['margin'].apply(assign_c_tier_status)
        
        # 🔥 แก้บัก SO Number ตรงนี้: จัดเรียงก่อนเปลี่ยนชื่อ!
        so_breakdown_df.sort_values(by='so_number', ascending=True, inplace=True)
        so_breakdown_df.reset_index(drop=True, inplace=True)

        so_breakdown_df.rename(columns={
            'so_number': 'SO Number', 
            'sales_service_amount': 'ยอดขาย', 
            'final_cost_amount': 'ต้นทุนรวม', 
            'po_cutting_cost': 'ทุนตัด',
            'po_service_cost': 'ทุนบริการ',
            'shipping_to_stock_cost': 'ทุนเข้าStock',
            'shipping_to_site_cost': 'ทุนเข้าSite',
            'excess_stock_shipping': 'หักส่วนต่างStock',
            'excess_site_shipping': 'หักส่วนต่างSite',
            'profit': 'กำไร', 
            'margin': 'Margin (%)',
            **_EXCESS_LABELS
        }, inplace=True)
        so_breakdown_df = _place_excess_cols(so_breakdown_df, 'ยอดขาย')
        
        return {
            'type': 'summary_other',
            'data': pd.DataFrame({'description': summary_desc, 'value': summary_val}),
            'final_commission': calculated_commission,
            'commission_pay_now': lot_pay_now,
            'commission_reserve': lot_reserve,
            'commission_project': lot_commission_project,
            'has_project_lot': has_project_lot,
            'debug_df': pd.DataFrame(debug_details),
            'so_breakdown_df': so_breakdown_df
        }

    # ==================================================================================
    # PLAN D (Logic คล้าย Plan C แต่ Fee/Rate ต่างกัน)
    # ==================================================================================
    elif plan_name == 'Plan D':
        if comm_df.empty: 
            return {'type': 'summary_other', 'data': pd.DataFrame({'description': ["ยอดรวม"], 'value': [0.0]})}
        
        comm_df = prepare_and_calculate_profit(comm_df)
        
        normal_margin_df = comm_df[comm_df['margin'] >= 10]
        below_margin_df = comm_df[comm_df['margin'] < 10]
        
        total_normal_sales = normal_margin_df['sales_service_amount'].sum()
        total_below_sales = below_margin_df['sales_service_amount'].sum()
        total_sales = total_normal_sales + total_below_sales
        
        normal_commission = 0.0
        below_tier_commission = 0.0
        calculated_commission = 0.0
        
        OPERATING_FEE = 750000.00 if operating_fee is None else operating_fee
        commission_base_normal = 0.0
        commission_base_below = 0.0

        if total_sales >= min_sales_target:
            brokerage = pd.to_numeric(comm_df['brokerage_fee'], errors='coerce').fillna(0)
            total_brokerage_fee = 0.0 if brokerage_from_profit else brokerage.sum()
            
            total_deduction_to_cascade = OPERATING_FEE + total_brokerage_fee

            commission_base_normal = max(0, total_normal_sales - total_deduction_to_cascade)
            normal_commission = commission_base_normal * 0.007 

            remaining_deduction = max(0, total_deduction_to_cascade - total_normal_sales)
            
            commission_base_below = max(0, total_below_sales - remaining_deduction)
            below_tier_commission = commission_base_below * 0.003 
            
            calculated_commission = normal_commission + below_tier_commission
        else:
             calculated_commission = 0.0
        
        gross_commission = calculated_commission + total_incentives
        pre_tax_commission = gross_commission - total_additional_deductions
        withholding_tax = pre_tax_commission * 0.03
        net_commission = pre_tax_commission - withholding_tax

        kpi_percent = (total_sales / sales_target * 100) if sales_target > 0 else 0.0

        debug_details = []
        debug_details.append({'รายการ': '## 1. สรุปยอดขาย (Sale Summary) ##', 'ค่า': ''})
        debug_details.append({'รายการ': 'Commission Plan', 'ค่า': plan_name})
        debug_details.extend(_excess_debug_rows(comm_df, 'รายการ', 'ค่า'))
        debug_details.append({'รายการ': ('สรุปยอดขายประจำเดือน (ยอดหลังหัก)' if 'sales_before_excess' in comm_df.columns else 'สรุปยอดขายประจำเดือน (Sales Base)'), 'ค่า': f"{total_sales:,.2f}"})
        
        debug_details.append({"รายการ": "เป้าหมายการขาย (KPI Target)", "ค่า": f"{sales_target:,.2f}"})
        if sales_target > 0:
            debug_details.append({"รายการ": "KPI Achievement", "ค่า": f"{kpi_percent:,.2f}%"})
        else:
            debug_details.append({"รายการ": "KPI Achievement", "ค่า": "(ไม่มีเป้า KPI)"})

        debug_details.append({'รายการ': '---', 'ค่า': ''})
        
        debug_details.append({"รายการ": "ยอดขายขั้นต่ำ (เงื่อนไขรับค่าคอม)", "ค่า": f"{min_sales_target:,.2f}"})
        
        if total_sales >= min_sales_target:
            debug_details.append({'รายการ': 'สถานะยอดขายขั้นต่ำ', 'ค่า': '✅ ผ่านเกณฑ์'})
            debug_details.append({'รายการ': '---', 'ค่า': ''})
            debug_details.append({'รายการ': '## 2. การคำนวณคอมมิชชั่น (Commission Calculation) ##', 'ค่า': ''})
            debug_details.append({'รายการ': 'ยอดหักรวม (ค่าดำเนินการ + นายหน้า)', 'ค่า': f"{total_deduction_to_cascade:,.2f}"})
            
            debug_details.append({'รายการ': 'ฐานคำนวณ Normal (หลังหัก)', 'ค่า': f"{commission_base_normal:,.2f}"})
            debug_details.append({'รายการ': '   * คอมฯ Normal (0.7%)', 'ค่า': f"{normal_commission:,.2f}"})
            
            if remaining_deduction > 0:
                debug_details.append({'รายการ': 'ยอดหักคงเหลือ (ไปหักต่อที่ Below Tier)', 'ค่า': f"{remaining_deduction:,.2f}"})
            
            debug_details.append({'รายการ': 'ฐานคำนวณ Below Tier (หลังหัก)', 'ค่า': f"{commission_base_below:,.2f}"})
            debug_details.append({'รายการ': '   * คอมฯ Below Tier (0.3%)', 'ค่า': f"{below_tier_commission:,.2f}"})
            
            debug_details.append({'รายการ': '---', 'ค่า': ''})
            debug_details.append({'รายการ': 'ยอดรวมคอมมิชชั่นที่คำนวณได้', 'ค่า': f"{calculated_commission:,.2f}"})
        else:
            debug_details.append({'รายการ': 'สถานะยอดขายขั้นต่ำ', 'ค่า': '❌ ไม่ผ่านเกณฑ์ (ยอดขายไม่ถึงขั้นต่ำ)'})
            debug_details.append({'รายการ': 'รวมคอมมิชชั่น', 'ค่า': '0.00'})
        
        debug_details.append({'รายการ': '---', 'ค่า': ''})
        debug_details.append({'รายการ': '## 3. สรุปยอดจ่ายสุทธิ (Final Payout) ##', 'ค่า': ''})
        if total_incentives > 0: debug_details.append({'รายการ': '(+) รวม Incentive เพิ่มเติม', 'ค่า': f"{total_incentives:,.2f}"})
        if total_additional_deductions > 0: debug_details.append({'รายการ': '(-) หักค่าใช้จ่ายอื่นๆ', 'ค่า': f"{-total_additional_deductions:,.2f}"})
        debug_details.append({'รายการ': 'ยอดคอมมิชชั่นก่อนหักภาษี (Pre-tax Base)', 'ค่า': f"{pre_tax_commission:,.2f}"})
        debug_details.append({'รายการ': f'(-) หัก ณ ที่จ่าย 3%', 'ค่า': f"{-withholding_tax:,.2f}"})
        debug_details.append({'รายการ': '=== ยอดโอนสุทธิ (Net Commission) ===', 'ค่า': f"{net_commission:,.2f}"})

        debug_df = pd.DataFrame(debug_details)
        
        so_breakdown_df = comm_df[[
            'so_number', 'sales_service_amount', 'final_cost_amount', 
            'po_cutting_cost', 'po_service_cost',
            'shipping_to_stock_cost', 'shipping_to_site_cost',
            'excess_stock_shipping', 'excess_site_shipping',
            'profit', 'margin', 'cost_multiplier'
        ] + _excess_cols(comm_df)].copy()
        
        so_breakdown_df['Status'] = np.where(so_breakdown_df['margin'] >= 10, 'Normal (>=10%)', 'Below Tier (<10%)')
        
        # 🔥 แก้บัก SO Number ตรงนี้: จัดเรียงก่อนเปลี่ยนชื่อ!
        so_breakdown_df.sort_values(by='so_number', ascending=True, inplace=True)
        so_breakdown_df.reset_index(drop=True, inplace=True)

        so_breakdown_df.rename(columns={
            'so_number': 'SO Number', 
            'sales_service_amount': 'ยอดขาย', 
            'final_cost_amount': 'ต้นทุนรวม', 
            'po_cutting_cost': 'ทุนตัด',
            'po_service_cost': 'ทุนบริการ',
            'shipping_to_stock_cost': 'ทุนเข้าStock',
            'shipping_to_site_cost': 'ทุนเข้าSite',
            'excess_stock_shipping': 'หักส่วนต่างStock',
            'excess_site_shipping': 'หักส่วนต่างSite',
            'profit': 'กำไร', 
            'margin': 'Margin (%)',
            **_EXCESS_LABELS
        }, inplace=True)
        so_breakdown_df = _place_excess_cols(so_breakdown_df, 'ยอดขาย')
        
        summary_desc = ["ยอดขาย Normal", "ยอดขาย Below Tier", "(-) หัก ค่าดำเนินการ/นายหน้า", "ฐานคอม Normal", "ยอดรวมค่าคอมที่คำนวณได้"]
        summary_val = [total_normal_sales, total_below_sales, total_deduction_to_cascade if total_sales >= min_sales_target else 0, commission_base_normal, calculated_commission]
        
        summary_desc.append("ยอดคอมมิชชั่นขั้นต้น (Gross Commission)"); summary_val.append(gross_commission)
        
        for k, v in additional_deductions.items():
            summary_desc.append(f"(-) หัก {k}")
            summary_val.append(v)

        summary_desc.extend(["ยอดคอมมิชชั่นก่อนหักภาษี", "(-) หัก ณ ที่จ่าย 3%", "ยอดสรุปคอมหลังหัก ณ ที่จ่าย"])
        summary_val.extend([pre_tax_commission, withholding_tax, net_commission])
        
        return {
            'type': 'summary_other', 
            'data': pd.DataFrame({'description': summary_desc, 'value': summary_val}),
            'final_commission': calculated_commission,
            'debug_df': debug_df,
            'so_breakdown_df': so_breakdown_df
        }
    
    else:   
         return {'type': 'error', 'message': f'ไม่พบ Plan ที่ชื่อว่า {plan_name}'}