# export_utils.py (ฉบับแก้ไขล่าสุด: เพิ่มฟังก์ชัน export รายละเอียดค่าคอม)

import tkinter as tk
from tkinter import messagebox, filedialog
import numpy as np
import pandas as pd
from datetime import datetime, date, timedelta
from dateutil.relativedelta import relativedelta
import traceback
import psycopg2.extras
from customtkinter import CTkToplevel, CTkFrame, CTkLabel, CTkButton
from custom_widgets import DateSelector

# --- START: เพิ่มคลาสสำหรับหน้าต่างเลือกช่วงเวลา ---
class DateRangeDialog(CTkToplevel):
    def __init__(self, master):
        super().__init__(master)
        self.title("เลือกช่วงเวลาสำหรับ Export")
        self.geometry("480x320")

        self.start_date = None
        self.end_date = None

        # --- Quick selection buttons ---
        button_frame = CTkFrame(self, fg_color="transparent")
        button_frame.pack(pady=15)
        CTkButton(button_frame, text="เดือนนี้", command=self.set_this_month).pack(side="left", padx=5)
        CTkButton(button_frame, text="เดือนที่แล้ว", command=self.set_last_month).pack(side="left", padx=5)
        CTkButton(button_frame, text="ปีนี้", command=self.set_this_year).pack(side="left", padx=5)

        # --- Manual date selectors ---
        date_frame = CTkFrame(self)
        date_frame.pack(pady=10, padx=20, fill="x")
        date_frame.grid_columnconfigure(1, weight=1)

        CTkLabel(date_frame, text="วันที่เริ่มต้น:").grid(row=0, column=0, padx=10, pady=10, sticky="w")
        self.start_date_selector = DateSelector(date_frame)
        self.start_date_selector.grid(row=0, column=1, padx=10, pady=10)

        CTkLabel(date_frame, text="วันที่สิ้นสุด:").grid(row=1, column=0, padx=10, pady=10, sticky="w")
        self.end_date_selector = DateSelector(date_frame)
        self.end_date_selector.grid(row=1, column=1, padx=10, pady=10)
        self.end_date_selector._set_to_today() # Set end date to today by default

        # --- Confirm/Cancel buttons ---
        confirm_frame = CTkFrame(self, fg_color="transparent")
        confirm_frame.pack(pady=20)
        CTkButton(confirm_frame, text="ตกลง", command=self.on_ok, width=120, font=("", 14, "bold")).pack(side="left", padx=10)
        CTkButton(confirm_frame, text="ยกเลิก", command=self.on_cancel, fg_color="gray").pack(side="left", padx=10)

        self.transient(master)
        self.grab_set()

    def set_this_month(self):
        today = date.today()
        start = today.replace(day=1)
        self.start_date_selector.set_date(start)
        self.end_date_selector.set_date(today)

    def set_last_month(self):
        today = date.today()
        first_day_of_this_month = today.replace(day=1)
        last_month = first_day_of_this_month - timedelta(days=1)
        start = last_month.replace(day=1)
        self.start_date_selector.set_date(start)
        self.end_date_selector.set_date(last_month)

    def set_this_year(self):
        today = date.today()
        start = today.replace(month=1, day=1)
        self.start_date_selector.set_date(start)
        self.end_date_selector.set_date(today)

    def on_ok(self):
        self.start_date = self.start_date_selector.get_date()
        self.end_date = self.end_date_selector.get_date()

        if not self.start_date:
            messagebox.showwarning("ข้อมูลไม่ครบ", "กรุณาเลือกวันที่เริ่มต้น", parent=self)
            return
        
        if not self.end_date:
            self.end_date = date.today() # ถ้าไม่เลือกวันที่สิ้นสุด ให้เป็นวันนี้

        if self.start_date > self.end_date:
            messagebox.showwarning("วันที่ผิดพลาด", "วันที่เริ่มต้นต้องมาก่อนวันที่สิ้นสุด", parent=self)
            return

        self.destroy()

    def on_cancel(self):
        self.start_date = None
        self.end_date = None
        self.destroy()
# --- END: เพิ่มคลาสสำหรับหน้าต่างเลือกช่วงเวลา ---


def export_approved_pos_to_excel(parent_window, pg_engine):
    """
    (เวอร์ชันแก้ไข) Export ข้อมูล PO ที่มีสถานะ 'Approved' ทั้งหมด
    พร้อมข้อมูล SO ที่เชื่อมกัน ออกเป็นไฟล์ Excel
    """
    dialog = DateRangeDialog(parent_window)
    parent_window.wait_window(dialog)

    start_date = dialog.start_date
    end_date = dialog.end_date

    if not start_date or not end_date:
        print("Export canceled by user.")
        return

    try:
        # --- [แก้ไข] ใช้ Query ที่ JOIN ตารางสมบูรณ์แล้ว ---
        query = """
        SELECT
            po.*,
            c.bill_date,
            c.customer_name,
            c.customer_type,
            c.sales_service_amount,
            c.sale_key,
            su.sale_name
        FROM
            purchase_orders po
        LEFT JOIN
            commissions c ON po.so_number = c.so_number AND c.is_active = 1
        LEFT JOIN
            sales_users su ON c.sale_key = su.sale_key
        WHERE
            po.status = 'Approved'
            AND po.timestamp::date BETWEEN %s AND %s
        ORDER BY
            po.timestamp DESC;
        """

        df = pd.read_sql_query(query, pg_engine, params=(start_date, end_date))

        if df.empty:
            messagebox.showwarning("ไม่มีข้อมูล", "ไม่พบข้อมูล PO ที่อนุมัติแล้วในช่วงเวลาที่เลือก", parent=parent_window)
            return

        # (แนะนำ) ดึง Header Map ตัวหลักมาจาก AppContainer เพื่อให้เป็นมาตรฐานเดียวกัน
        header_map = {}
        if hasattr(parent_window, 'app_container') and hasattr(parent_window.app_container, 'HEADER_MAP'):
             header_map = parent_window.app_container.HEADER_MAP
        
        # แปลงชื่อคอลัมน์ทั้งหมดเท่าที่มีใน Map
        df.rename(columns=lambda c: header_map.get(c, c), inplace=True)

        default_filename = f"approved_po_export_{datetime.now().strftime('%Y%m%d')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="บันทึกไฟล์ PO ที่อนุมัติแล้ว",
            initialfile=default_filename,
            parent=parent_window
        )

        if save_path:
            df.to_excel(save_path, index=False)
            messagebox.showinfo("สำเร็จ", f"Export ข้อมูลทั้งหมดเรียบร้อยแล้วที่:\n{save_path}", parent=parent_window)

    except Exception as e:
        messagebox.showerror("ผิดพลาด", f"ไม่สามารถ Export ไฟล์ได้: {e}", parent=parent_window)
        traceback.print_exc()


# --- START: ฟังก์ชันใหม่สำหรับ Export รายละเอียดค่าคอม ---

def export_commission_details_to_excel(parent_window, pg_engine, sale_key, sale_name=""):
    """
    Export ข้อมูลรายละเอียดค่าคอมมิชชั่น (สันนิษฐานว่าสถานะ 'Paid') 
    สำหรับพนักงานขายที่เลือก (sale_key) ตามช่วงวันที่
    """
    # 1. เปิดหน้าต่างเลือกช่วงวันที่
    dialog = DateRangeDialog(parent_window)
    parent_window.wait_window(dialog)

    start_date = dialog.start_date
    end_date = dialog.end_date

    if not start_date or not end_date:
        print("Export canceled by user.")
        return

    try:
        # 2. สร้าง Query เพื่อดึงข้อมูล
        # (เราจะดึงเฉพาะรายการ 'Paid' ที่อยู่ในช่วงวันที่ที่เลือก และสำหรับ sale_key นี้)
        query = """
        SELECT
            c.so_number,
            c.bill_date,
            c.customer_name,
            c.customer_type,
            c.sales_service_amount,
            c.final_sales_amount,
            c.final_cost_amount,
            c.final_gp,
            c.final_margin,
            c.final_commission,
            c.commission_plan,
            c.status,
            su.sale_name
        FROM
            commissions c
        LEFT JOIN
            sales_users su ON c.sale_key = su.sale_key
        WHERE
            c.sale_key = %s
            AND c.bill_date::date BETWEEN %s AND %s
            AND c.is_active = 1
            AND c.status = 'Paid'  -- ดึงเฉพาะรายการที่จ่ายแล้ว
        ORDER BY
            c.bill_date DESC;
        """
        
        # 3. ดึงข้อมูลด้วย Pandas
        df = pd.read_sql_query(query, pg_engine, params=(sale_key, start_date, end_date))

        if df.empty:
            messagebox.showwarning("ไม่มีข้อมูล", 
                                   f"ไม่พบข้อมูลค่าคอมมิชชั่นที่ 'Paid' ของ {sale_name}\n"
                                   f"ในช่วงวันที่ {start_date.strftime('%d/%m/%Y')} ถึง {end_date.strftime('%d/%m/%Y')}", 
                                   parent=parent_window)
            return

        # 4. แปลงชื่อคอลัมน์ (ใช้ HEADER_MAP จาก AppContainer ถ้ามี)
        header_map = {}
        if hasattr(parent_window, 'app_container') and hasattr(parent_window.app_container, 'HEADER_MAP'):
             header_map = parent_window.app_container.HEADER_MAP
        
        df.rename(columns=lambda c: header_map.get(c, c), inplace=True)
        
        # 5. ถามที่บันทึกไฟล์
        safe_sale_name = sale_name.replace(" ", "_") if sale_name else sale_key
        default_filename = (f"commission_paid_{safe_sale_name}_"
                            f"{start_date.strftime('%Y%m%d')}_to_{end_date.strftime('%Y%m%d')}.xlsx")
        
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="บันทึกรายละเอียดค่าคอมมิชชั่นที่จ่ายแล้ว",
            initialfile=default_filename,
            parent=parent_window
        )

        # 6. บันทึกไฟล์ Excel
        if save_path:
            df.to_excel(save_path, index=False)
            messagebox.showinfo("สำเร็จ", f"Export ข้อมูลสำเร็จ!\nบันทึกที่: {save_path}", parent=parent_window)

    except Exception as e:
        messagebox.showerror("ผิดพลาด", f"ไม่สามารถ Export ไฟล์ได้: {e}", parent=parent_window)
        traceback.print_exc()

# --- END: ฟังก์ชันใหม่ ---

import json
import business_logic
import psycopg2.extras # <--- อาจจะต้องเพิ่ม import นี้ ถ้ายังไม่มี

def export_payout_so_list_to_excel(parent_window, app_container, payout_id):
    """
    (แก้ไขใหม่) Export รายการ SO โดยคำนวณ Margin และ Status 
    ให้ตรงกับหน้าจอ PayoutDetailWindow 100%
    """
    conn = None
    try:
        conn = app_container.get_connection()
        
        # 1. ดึงข้อมูล Log
        with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
            cursor.execute("SELECT so_ids_json, sale_key, detail_json, commission_year, commission_month "
                           "FROM commission_payout_logs WHERE id = %s", (payout_id,))
            log_data = cursor.fetchone()

        if not log_data:
            messagebox.showerror("ไม่พบข้อมูล", f"ไม่พบข้อมูล Payout Log ID: {payout_id}", parent=parent_window)
            return
            
        sale_key = log_data['sale_key']
        try:
            so_id_list = json.loads(log_data['so_ids_json'])
            so_ids_in_log = tuple(so_id_list)
        except:
            so_ids_in_log = ()

        if not so_ids_in_log:
            messagebox.showwarning("ไม่มีข้อมูล", "ไม่พบรายการ SO ในรอบการจ่ายนี้", parent=parent_window)
            return

        # 2. [แก้ไข Query] ดึงตัวแปรที่ต้องใช้คำนวณมาให้ครบ
        placeholders = ', '.join(['%s'] * len(so_ids_in_log))
        query = f"""
            SELECT 
                so_number, 
                sales_service_amount,   -- ยอดขายสินค้า (ตัวตั้ง)
                final_sales_amount,     -- ยอดขายสุทธิ
                final_cost_amount,      -- ต้นทุน
                cost_multiplier,        -- ตัวคูณต้นทุน
                difference_amount,      -- ส่วนต่าง
                brokerage_fee,
                brokerage_vat_option
            FROM commissions
            WHERE id IN ({placeholders})
        """
        df = pd.read_sql_query(query, app_container.pg_engine, params=so_ids_in_log)
        
        if df.empty:
            messagebox.showwarning("เตือน", "ไม่พบข้อมูล SO ในฐานข้อมูล", parent=parent_window)
            return

        # 3. [เพิ่ม Logic การคำนวณ] แบบเดียวกับ PayoutDetailWindow เป๊ะๆ
        
        # เตรียมตัวแปร (กันค่าว่าง)
        sales_product_only = pd.to_numeric(df['sales_service_amount'], errors='coerce').fillna(0)
        final_cost = pd.to_numeric(df['final_cost_amount'], errors='coerce').fillna(0)
        multiplier = pd.to_numeric(df['cost_multiplier'], errors='coerce').fillna(1.03)
        diff_amt = pd.to_numeric(df['difference_amount'], errors='coerce').fillna(0)
        
        # คำนวณกำไร (Profit) สูตร: (ยอดขายสินค้า - (ต้นทุน * ตัวคูณ)) + ส่วนต่าง
        profit = (sales_product_only - (final_cost * multiplier)) + diff_amt
        if business_logic.brokerage_deducts_from_profit((log_data['commission_year'], log_data['commission_month'])):
            profit = profit - business_logic.brokerage_cost(df)
        # ต้นทุนรวมที่ใช้เทียบ (หลังคูณตัวคูณแล้ว) — ใช้เป็นตัวหารของ Mark up %
        total_cost_used = final_cost * multiplier

        # คำนวณ Gross Margin % — [ตาม PM] เปลี่ยนชื่อจาก "Margin" เป็น "Gross Margin" (สูตรเดิมไม่เปลี่ยน)
        # สูตร: (Profit / ยอดขายสินค้า) * 100
        df['calculated_margin'] = (profit / sales_product_only.replace(0, np.nan)) * 100
        df['calculated_margin'] = df['calculated_margin'].fillna(0.0)

        # [ตาม PM] เพิ่ม Mark up % = (Profit / ต้นทุนรวม) * 100 — คนละสูตรกับ Gross Margin (ตัวหารเป็นต้นทุน ไม่ใช่ยอดขาย)
        df['calculated_markup'] = (profit / total_cost_used.replace(0, np.nan)) * 100
        df['calculated_markup'] = df['calculated_markup'].fillna(0.0)

        # กำหนดสถานะ (Status)
        df['status'] = df['calculated_margin'].apply(lambda x: 'Normal' if x >= 10.0 else 'Below Tier')

        # 4. จัดเตรียมคอลัมน์สำหรับ Export
        header_map = {}
        if hasattr(app_container, 'HEADER_MAP'):
             header_map = app_container.HEADER_MAP

        # Rename ให้สวยงาม
        df.rename(columns={
            'so_number': header_map.get('so_number', 'SO Number'),
            'sales_service_amount': 'ยอดขายสินค้า (Base)',
            'final_sales_amount': 'ยอดขายรวมสุทธิ (Final)',
            'calculated_margin': 'Gross Margin ที่คำนวณ (%)',
            'calculated_markup': 'Mark up ที่คำนวณ (%)',
            'status': 'สถานะ (Status)'
        }, inplace=True)

        # เลือกเฉพาะคอลัมน์ที่จำเป็น
        export_cols = [
            header_map.get('so_number', 'SO Number'),
            'สถานะ (Status)',
            'ยอดขายสินค้า (Base)',
            'Gross Margin ที่คำนวณ (%)',
            'Mark up ที่คำนวณ (%)',
            'ยอดขายรวมสุทธิ (Final)'
        ]
        
        # กรองเอาเฉพาะที่มีอยู่จริงใน df
        final_cols = [c for c in export_cols if c in df.columns]
        df_export = df[final_cols]

        # 4.5 รอบ พ.ย. 2569 เป็นต้นไป: ใช้ตัวเลขที่แช่ไว้ในใบจ่าย (ตรงกับที่ใช้คิดค่าคอมจริง) — ยอดก่อนหัก / ส่วนเกินที่หัก /
        #     ยอดหลังหัก และ Margin/Mark up ตามสูตรคิดค่าคอม (สูตรเดิมข้างบนไม่แยกค่าตัดและไม่หักส่วนเกิน ตัวเลขจะไม่ตรงกับที่จ่ายจริง)
        notes_df = None
        try:
            import business_logic
            if business_logic.excess_deducts_from_sales((log_data['commission_year'], log_data['commission_month'])):
                stored = (json.loads(log_data['detail_json']) or {}).get('breakdown') or []
                rows_new = []
                for b in stored:
                    before = b.get('ยอดขายก่อนหัก')
                    excess = b.get('หักส่วนเกินค่าส่ง/ค่าตัด (จากยอดขาย)')
                    after = b.get('ยอดขาย', b.get('ยอดขายรวม'))
                    if before is None or excess is None or after is None:
                        continue
                    profit = b.get('กำไรสุทธิ', b.get('กำไร'))
                    cost = b.get('ต้นทุนสินค้า', b.get('ต้นทุนรวม'))
                    mult = b.get('cost_multiplier') or 1.03
                    markup = None
                    try:
                        if profit is not None and cost and float(cost) * float(mult) != 0:
                            markup = float(profit) / (float(cost) * float(mult)) * 100
                    except Exception:
                        markup = None
                    rows_new.append({
                        'SO Number': b.get('SO Number', b.get('so_number')),
                        'สถานะ (Status)': b.get('Status'),
                        'ยอดขายก่อนหัก (ยอดจริงของ SO)': before,
                        'หักส่วนเกินค่าส่ง/ค่าตัด (PO > SO)': excess,
                        'ยอดขายหลังหัก (ใช้คิดค่าคอม)': after,
                        'กำไรสุทธิ': profit,
                        'Gross Margin (%)': b.get('Margin (%)'),
                        'Mark up (%)': markup,
                    })
                if rows_new:
                    df_export = pd.DataFrame(rows_new)
                    notes_df = pd.DataFrame({'หมายเหตุวิธีคิด (ตั้งแต่รอบค่าคอม พ.ย. 2569)': [
                        "ถ้าต้นทุนค่าส่ง/ค่าตัด/เจาะใน PO มากกว่าที่เก็บลูกค้าใน SO (= ส่วนเกิน) ระบบหักส่วนเกินออกจากยอดขายของ SO นั้น",
                        "ยอดขายหลังหักใช้คิด Margin, ค่าคอม และยอดนับเป้า KPI   |   กำไรสุทธิเท่าเดิม (หักที่ยอดขายหรือกำไรได้กำไรเท่ากัน)",
                        "ยอดขายจริงของ SO ในระบบไม่ถูกแก้ไข   |   ตัวเลขในไฟล์นี้คือค่าที่บันทึกไว้ ณ วันที่จ่าย (ไม่เปลี่ยนแม้ PO ถูกแก้ภายหลัง)",
                        "Plan B คิดเป็นกลุ่ม PO: ถ้าแถวมีหลาย SO คั่นด้วยจุลภาค ตัวเลขเป็นยอดรวมของกลุ่ม",
                    ]})
        except Exception as _e:
            print(f"export: stored breakdown unavailable, using recalculated values: {_e}")

        # 5. ถามที่บันทึกไฟล์
        default_filename = f"Payout_{payout_id}_{sale_key}_SOs_{datetime.now().strftime('%Y%m%d')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="บันทึกรายการ SO ที่จ่ายแล้ว",
            initialfile=default_filename,
            parent=parent_window
        )

        # 6. บันทึก
        if save_path:
            if notes_df is not None:
                with pd.ExcelWriter(save_path) as _xw:
                    df_export.to_excel(_xw, index=False, sheet_name='รายการ SO')
                    notes_df.to_excel(_xw, index=False, sheet_name='วิธีคิด')
            else:
                df_export.to_excel(save_path, index=False)
            messagebox.showinfo("สำเร็จ", f"Export รายการ SO สำเร็จ! (ตรงกับหน้าจอ)\nบันทึกที่: {save_path}", parent=parent_window)

    except Exception as e:
        messagebox.showerror("ผิดพลาด", f"ไม่สามารถ Export ไฟล์ได้: {e}", parent=parent_window)
        traceback.print_exc()
    finally:
        if conn:
            app_container.release_connection(conn)


# --- START: ฟังก์ชัน Export ตาราง Markup Guide (จัดซื้อ) ---
def export_markup_guide_to_excel(parent_window, pg_engine, search_text="", category="ทั้งหมด"):
    """
    Export ตาราง Markup Guide (T1-T5 ต่อ SKU) เป็น Excel
    รูปแบบตารางแบนราบ (1 แถว/SKU, คอลัมน์ T1-T5 เรียงข้างกัน) — ตามที่ PM เลือก
    ใช้ filter (คำค้นหา/หมวดหมู่) เดียวกับที่กำลังดูอยู่บนหน้าจอ แต่ไม่จำกัด 500 รายการเหมือนบนตาราง
    รวมทุก SKU ที่ค้นเจอ แม้ยังไม่ได้ตั้ง Tier เลย (0/5) — ใช้เป็น template แก้ไข/นำกลับเข้าระบบได้ในอนาคต
    """
    try:
        query = "SELECT p.product_code, p.product_name, p.category FROM products p WHERE 1=1"
        params = []
        if search_text:
            query += " AND (p.product_code ILIKE %s OR p.product_name ILIKE %s)"
            params += [f"%{search_text}%", f"%{search_text}%"]
        if category and category != "ทั้งหมด":
            query += " AND p.category = %s"
            params.append(category)
        query += " ORDER BY p.product_code"

        df = pd.read_sql_query(query, pg_engine, params=tuple(params))
        if df.empty:
            messagebox.showwarning("ไม่มีข้อมูล", "ไม่พบสินค้าตามเงื่อนไขที่เลือก", parent=parent_window)
            return

        codes = df["product_code"].tolist()
        tdf = pd.read_sql_query(
            "SELECT product_code, tier, markup_percent, price_min, price_max, weight_min, weight_max "
            "FROM markup_guide_tiers WHERE product_code = ANY(%s)",
            pg_engine, params=(codes,))
        tiers_by_sku = {code: g.set_index("tier").to_dict("index") for code, g in tdf.groupby("product_code")}

        rows = []
        for _, r in df.iterrows():
            code = r["product_code"]
            tiers = tiers_by_sku.get(code, {})
            row = {
                "รหัสสินค้า (SKU)": code,
                "ชื่อสินค้า": r["product_name"] or "",
                "หมวดหมู่": r["category"] or "",
            }
            for t in range(1, 6):
                trow = tiers.get(t)
                row[f"T{t} Markup %"] = trow["markup_percent"] if trow else None
                row[f"T{t} ราคาต่ำสุด"] = trow["price_min"] if trow else None
                row[f"T{t} ราคาสูงสุด"] = trow["price_max"] if trow else None
                row[f"T{t} น้ำหนักรวมต่ำสุด (กก.)"] = trow["weight_min"] if trow else None
                row[f"T{t} น้ำหนักรวมสูงสุด (กก.)"] = trow["weight_max"] if trow else None
            rows.append(row)

        df_export = pd.DataFrame(rows)

        default_filename = f"markup_guide_export_{datetime.now().strftime('%Y%m%d')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="บันทึกไฟล์ Markup Guide",
            initialfile=default_filename,
            parent=parent_window
        )

        if save_path:
            df_export.to_excel(save_path, index=False)
            messagebox.showinfo("สำเร็จ", f"Export Markup Guide เรียบร้อยแล้ว ({len(df_export)} รายการ)\nบันทึกที่: {save_path}",
                                 parent=parent_window)

    except Exception as e:
        messagebox.showerror("ผิดพลาด", f"ไม่สามารถ Export ไฟล์ได้: {e}", parent=parent_window)
        traceback.print_exc()
# --- END: ฟังก์ชัน Export ตาราง Markup Guide (จัดซื้อ) ---


# --- START: ฟังก์ชัน Export ตาราง Customer Monitoring ---
def export_customer_monitoring_to_excel(parent_window, df_export, year_thai):
    """
    Export ตาราง Customer Monitoring (ยอดขายรายลูกค้า) ที่กำลังแสดงอยู่บนจอ ออกเป็น Excel
    df_export ต้องเป็น DataFrame ที่จัดคอลัมน์/ลำดับแถวตามที่แสดงบนจอแล้ว (รวมแถว "รวมทั้งหมด" ท้ายตาราง)
    ถูกสร้างจาก customer_monitoring.py (มี pivot/format logic อยู่แล้ว) — ฟังก์ชันนี้แค่จัดการ save dialog
    """
    try:
        if df_export is None or df_export.empty:
            messagebox.showwarning("ไม่มีข้อมูล", "ไม่พบข้อมูลให้ Export", parent=parent_window)
            return

        default_filename = f"customer_monitoring_{year_thai}_{datetime.now().strftime('%Y%m%d')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="บันทึกไฟล์ Customer Monitoring",
            initialfile=default_filename,
            parent=parent_window
        )

        if save_path:
            df_export.to_excel(save_path, index=False)
            messagebox.showinfo("สำเร็จ", f"Export ข้อมูลเรียบร้อยแล้ว ({len(df_export)} แถว)\nบันทึกที่: {save_path}",
                                 parent=parent_window)

    except Exception as e:
        messagebox.showerror("ผิดพลาด", f"ไม่สามารถ Export ไฟล์ได้: {e}", parent=parent_window)
        traceback.print_exc()
# --- END: ฟังก์ชัน Export ตาราง Customer Monitoring ---


# --- START: ฟังก์ชัน Export ตาราง สรุปยอดขาย vs เป้าหมาย (Sales Manager) ---
def export_sales_target_to_excel(parent_window, df_export, period_label):
    """
    Export ตาราง "สรุปยอดขาย vs เป้าหมาย" เป็น Excel — แยกคอลัมน์ตามเดือนในช่วงที่เลือก
    พร้อมคอลัมน์สรุปรวมทั้งช่วง (เป้าหมาย/ยอดขายจริง/%/ส่วนต่าง) ท้ายตาราง
    df_export ถูกจัดคอลัมน์/แถวไว้แล้วจาก sales_manager_screen.py — ฟังก์ชันนี้แค่จัดการ save dialog
    """
    try:
        if df_export is None or df_export.empty:
            messagebox.showwarning("ไม่มีข้อมูล", "ไม่พบข้อมูลให้ Export", parent=parent_window)
            return

        safe_period = period_label.replace(" ", "_").replace("/", "-")
        default_filename = f"sales_target_{safe_period}_{datetime.now().strftime('%Y%m%d')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="บันทึกไฟล์สรุปยอดขาย vs เป้าหมาย",
            initialfile=default_filename,
            parent=parent_window
        )

        if save_path:
            df_export.to_excel(save_path, index=False)
            messagebox.showinfo("สำเร็จ", f"Export ข้อมูลเรียบร้อยแล้ว ({len(df_export)} แถว)\nบันทึกที่: {save_path}",
                                 parent=parent_window)

    except Exception as e:
        messagebox.showerror("ผิดพลาด", f"ไม่สามารถ Export ไฟล์ได้: {e}", parent=parent_window)
        traceback.print_exc()
# --- END: ฟังก์ชัน Export ตาราง สรุปยอดขาย vs เป้าหมาย (Sales Manager) ---