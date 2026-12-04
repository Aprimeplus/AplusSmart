import tkinter as tk
from tkinter import ttk, filedialog
from customtkinter import (CTkFrame, CTkLabel, CTkEntry, CTkFont, CTkButton,
                           CTkScrollableFrame, CTkOptionMenu, CTkCheckBox, CTkTabview, CTkComboBox,
                           CTkToplevel, CTkRadioButton, CTkSegmentedButton, CTkInputDialog)
from tkinter import messagebox
from datetime import datetime, timedelta
try:
    from tkcalendar import DateEntry as _DateEntry
    class _PatchedDE(_DateEntry):
        def _on_focus_out_cal(self, event):
            try:
                focused = self._top_cal.focus_get()
                if focused and str(focused).startswith(str(self._top_cal)):
                    return
            except Exception:
                pass
            super()._on_focus_out_cal(event)
        def _drop_down(self):
            super()._drop_down()
            if hasattr(self, '_top_cal') and self._top_cal:
                self._top_cal.bind("<FocusOut>", self._on_focus_out_cal)
    _HAS_CAL = True
except ImportError:
    _HAS_CAL = False
import json
import psycopg2
import psycopg2.errors
import psycopg2.extras
import pandas as pd
import numpy as np
from PIL import Image, ImageTk
import traceback
import time 
import re

from export_utils import export_approved_pos_to_excel
from custom_widgets import NumericEntry, DateSelector, AutoCompleteEntry
from simple_async import SimpleAsyncHelper, show_loading_message, hide_loading_message
from purchasing_windows import SOFinderDialog
from daily_report_widget import DailyReportWidget
from daily_report_purchasing import PurchasingDailyBoard
from cost_benchmark import CostBenchmarkScreen
from dashboard_cost import DashboardCostScreen
from pdf_utils import export_approved_pos_to_pdf
from po_selection_dialog import POSelectionDialog
from super_supplier_list import SuggestedSupplierPopup, SuperSupplierTab
from markup_guide_screen import MarkupGuideTab
import utils
from post_verify_alerts import sync_so_status_after_po_save, sales_side_warning
from paid_lock import cur_is_so_paid, cur_is_po_paid, LOCK_MSG
import po_delivery
from delivery_tracking import PurchasingTrackingView

# 🟢 พจนานุกรมแปลสถานะเป็นภาษาไทย (เอาไว้แสดงผลบนหน้าจอ UI)
STATUS_THAI_MAP = {
    'Draft': 'ฉบับร่าง',
    'Edited': 'แก้ไข/บันทึกร่าง',
    'Pending Sale Manager Approval': 'รอ ผจก.ฝ่ายขายอนุมัติ',
    'Pending PU':       'รอจัดซื้อรับงาน',
    'PO In Progress':   'อยู่ระหว่างจัดซื้อ',
    'Pending Approval': 'อยู่ระหว่างจัดซื้อ',
    'Approved':         'อยู่ระหว่างจัดซื้อ',
    'Rejected':         'ถูกตีกลับให้แก้ไข',
    'Rejected by SM':   'ผจก.ขาย ตีกลับ',
    'PO Sent':          'เปิด PO สำเร็จ',
    'Cancelled': 'ยกเลิก',
    'Cancelled by PU': 'ยกเลิกโดยจัดซื้อ'
}

class SubmitPODialog(CTkToplevel):
    def __init__(self, master, purchasing_screen_instance):
        super().__init__(master)
        self.purchasing_screen = purchasing_screen_instance
        self.app_container = purchasing_screen_instance.app_container
        self.user_key = purchasing_screen_instance.user_key
        self.checkbox_list = []

        self.title("เลือกรายการ PO ที่จะส่งอนุมัติ")
        self.geometry("800x600")
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)
        
        top_frame = CTkFrame(self, fg_color="transparent")
        top_frame.grid(row=0, column=0, padx=15, pady=(10, 0), sticky="ew")
        self.select_all_var = tk.IntVar(value=0)
        self.select_all_checkbox = CTkCheckBox(top_frame, text="เลือกทั้งหมด", variable=self.select_all_var, command=self._toggle_all_checkboxes, font=CTkFont(weight="bold"))
        self.select_all_checkbox.pack(anchor="w")

        self.scroll_frame = CTkScrollableFrame(self, label_text="รายการ PO ที่เป็นฉบับร่าง")
        self.scroll_frame.grid(row=1, column=0, padx=15, pady=5, sticky="nsew")
        
        button_frame = CTkFrame(self, fg_color="transparent")
        button_frame.grid(row=2, column=0, padx=15, pady=10, sticky="ew")
        button_frame.grid_columnconfigure((0,1), weight=1)
        
        self.submit_button = CTkButton(button_frame, text="ยืนยันการส่งอนุมัติ (0)", command=self._confirm_submission, state="disabled")
        self.submit_button.grid(row=0, column=0, padx=(0,5), sticky="ew")
        
        CTkButton(button_frame, text="ยกเลิก", fg_color="gray", command=self.destroy).grid(row=0, column=1, padx=(5,0), sticky="ew")

        self.after(50, self._populate_po_list)
        self.transient(master)
        self.grab_set()

    def _populate_po_list(self):
        try:
            query = "SELECT id, po_number, so_number, supplier_name FROM purchase_orders WHERE user_key = %s AND status = 'Draft' ORDER BY timestamp DESC"
            df = pd.read_sql_query(query, self.app_container.pg_engine, params=(self.user_key,))

            if df.empty:
                CTkLabel(self.scroll_frame, text="ไม่พบรายการที่เป็นฉบับร่าง").pack(pady=20)
                self.select_all_checkbox.configure(state="disabled")
                return

            for _, row in df.iterrows():
                checkbox_var = tk.IntVar(value=0)
                checkbox_var.trace_add("write", self._update_submit_button_state)
                
                po_id = row['id']
                po_text = f"PO: {row['po_number']} | SO: {row['so_number']} | Supplier: {row['supplier_name']}"
                
                cb = CTkCheckBox(self.scroll_frame, text=po_text, variable=checkbox_var)
                cb.pack(anchor="w", padx=10, pady=5)
                self.checkbox_list.append((checkbox_var, po_id, row.to_dict()))

        except Exception as e:
            messagebox.showerror("Database Error", f"ไม่สามารถโหลดรายการ PO ได้: {e}", parent=self)
            self.destroy()

    def _toggle_all_checkboxes(self):
        is_selected = self.select_all_var.get()
        for var, _, _ in self.checkbox_list:
            var.set(is_selected)

    def _update_submit_button_state(self, *args):
        selected_count = sum(var.get() for var, _, _ in self.checkbox_list)
        self.submit_button.configure(text=f"ยืนยันการส่งอนุมัติ ({selected_count})")
        self.submit_button.configure(state="normal" if selected_count > 0 else "disabled")

    def _confirm_submission(self):
        selected_records = [(po_id, record_data) for var, po_id, record_data in self.checkbox_list if var.get() == 1]
        
        if not selected_records:
            messagebox.showwarning("ยังไม่ได้เลือก", "กรุณาเลือก PO อย่างน้อย 1 รายการ", parent=self)
            return

        if not messagebox.askyesno("ยืนยัน", f"คุณต้องการส่ง PO จำนวน {len(selected_records)} รายการเพื่อขออนุมัติใช่หรือไม่?", parent=self):
            return
            
        print(f"\n--- DEBUG: Starting _confirm_submission for {len(selected_records)} POs ---")

        selected_ids = [po_id for po_id, _ in selected_records]
        conn = None
        try:
            conn = self.app_container.get_connection()
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                
                # 1. อัปเดตสถานะ PO
                ids_tuple = tuple(selected_ids)
                update_query = """
                    UPDATE purchase_orders 
                    SET status = 'Pending Approval', approval_status = 'Pending Mgr 1' 
                    WHERE id IN %s
                """
                cursor.execute(update_query, (ids_tuple,))
                
                # 2. คำนวณยอดค่าขนส่งใหม่ (Sync Logic)
                affected_so_numbers = list(set(rec['so_number'] for _, rec in selected_records))
                for so_number in affected_so_numbers:
                    cursor.execute("""
                        SELECT SUM(COALESCE(shipping_to_stock_cost, 0) + COALESCE(shipping_to_site_cost, 0))
                        FROM purchase_orders
                        WHERE so_number = %s AND status IN ('Pending Approval', 'Approved')
                    """, (so_number,))
                    new_total_shipping_cost = cursor.fetchone()[0] or 0.0
                    
                    cursor.execute("""
                        UPDATE commissions
                        SET payment_before_vat = %s
                        WHERE so_number = %s AND is_active = 1
                    """, (new_total_shipping_cost, so_number))

                # 3. สร้าง Notification
                cursor.execute("SELECT sale_key, role FROM sales_users WHERE role IN ('Purchasing Manager', 'Manager', 'Director') AND status = 'Active'")
                managers = cursor.fetchall()
                
                if not managers:
                    print("⚠️ WARNING: No Manager found! Notifications skipped.")
                
                notif_data = []
                for po_id, record_data in selected_records:
                    message = f"PO ใหม่ ({record_data['po_number']}) รอการอนุมัติจากผู้จัดการ"
                    for sale_key, role in managers:
                        notif_data.append((sale_key, message, False, po_id))
                
                if notif_data:
                    psycopg2.extras.execute_values(
                        cursor,
                        "INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id) VALUES %s",
                        notif_data
                    )
            
            conn.commit()
            messagebox.showinfo("สำเร็จ", f"ส่ง PO จำนวน {len(selected_ids)} รายการเพื่อขออนุมัติเรียบร้อยแล้ว", parent=self.purchasing_screen)
            
            self.purchasing_screen._update_tasks_badge()
            self.destroy()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการส่งข้อมูล: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

# --- Helper Window Classes ---
class MyTasksWindow(CTkToplevel):
    def __init__(self, master, purchasing_screen_instance):
        super().__init__(master)
        self.purchasing_screen = purchasing_screen_instance
        self.app_container = purchasing_screen_instance.app_container
        self.user_key = purchasing_screen_instance.user_key
        self.label_font = purchasing_screen_instance.label_font
        
        self.new_so_current_page = 0
        self.new_so_rows_per_page = 15
        self.new_so_search_term = ""

        self.title("งานของฉัน (My Tasks)")
        self.geometry("900x600")
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        
        self._create_my_tasks_view(self)
        self.after(50, self.load_tasks)
        
        self.transient(master)
        self.grab_set()

    def _create_my_tasks_view(self, parent):
        header = CTkFrame(parent, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=10, pady=(10,5))
        CTkLabel(header, text="งานของฉัน (My Tasks)", font=CTkFont(size=18, weight="bold")).pack(side="left")
        CTkButton(header, text="Refresh All", command=self.load_tasks, width=100).pack(side="right")
        
        self.task_tab_view = CTkTabview(parent, corner_radius=10)
        self.task_tab_view.grid(row=1, column=0, sticky="nsew", padx=10, pady=5)

        self.new_so_tab = self.task_tab_view.add("SO ใหม่รอสร้าง PO")
        self.in_progress_tab = self.task_tab_view.add("งานที่กำลังดำเนินการ (SO/PO Drafts)")
        self.rejected_tab = self.task_tab_view.add("งานที่ถูกปฏิเสธ (Rejected)")

        self.new_so_tab.grid_columnconfigure(0, weight=1)
        self.new_so_tab.grid_rowconfigure(2, weight=1)

        # 1. Search Frame
        search_frame = CTkFrame(self.new_so_tab)
        search_frame.grid(row=0, column=0, sticky="ew", padx=5, pady=5)
        search_frame.grid_columnconfigure(0, weight=1)
        self.new_so_search_entry = CTkEntry(search_frame, placeholder_text="ค้นหา SO หรือ ชื่อลูกค้า...")
        self.new_so_search_entry.grid(row=0, column=0, sticky="ew", padx=(10,5), pady=10)
        CTkButton(search_frame, text="ค้นหา", command=self._search_new_so_tasks, width=80).grid(row=0, column=1, padx=5, pady=10)
        CTkButton(search_frame, text="ล้างค่า", command=self._clear_search_and_refresh, fg_color="gray", width=80).grid(row=0, column=2, padx=5, pady=10)

        # 2. Pagination Frame
        pagination_frame = CTkFrame(self.new_so_tab, fg_color="transparent")
        pagination_frame.grid(row=1, column=0, sticky="ew", padx=5, pady=0)
        self.new_so_prev_button = CTkButton(pagination_frame, text="<< หน้าก่อนหน้า", command=self._new_so_prev_page, state="disabled")
        self.new_so_prev_button.pack(side="left")
        self.new_so_page_label = CTkLabel(pagination_frame, text="Page 1 / 1")
        self.new_so_page_label.pack(side="left", expand=True)
        self.new_so_next_button = CTkButton(pagination_frame, text="หน้าถัดไป >>", command=self._new_so_next_page, state="disabled")
        self.new_so_next_button.pack(side="right")

        # 3. Scroll Frame
        self.new_so_scroll_frame = CTkScrollableFrame(self.new_so_tab)
        self.new_so_scroll_frame.grid(row=2, column=0, sticky="nsew", padx=5, pady=5)
        
        # --- Layout เดิมสำหรับแท็บอื่นๆ ---
        self.in_progress_scroll_frame = CTkScrollableFrame(self.in_progress_tab)
        self.in_progress_scroll_frame.pack(fill="both", expand=True, padx=5, pady=5)
        self.in_progress_scroll_frame.grid_columnconfigure(0, weight=1)
        so_zone = CTkFrame(self.in_progress_scroll_frame, fg_color="#F0F9FF", corner_radius=10); so_zone.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 5)); so_zone.grid_columnconfigure(0, weight=1)
        CTkLabel(so_zone, text="SO ที่กำลังดำเนินการ", font=CTkFont(size=16, weight="bold")).pack(anchor="w", padx=15, pady=(10, 0))
        CTkLabel(so_zone, text="(SO ที่คุณ Claim มาแล้ว แต่ยังไม่ได้สร้าง PO)", font=CTkFont(size=12, slant="italic"), text_color="gray50").pack(anchor="w", padx=15, pady=(0, 10))
        self.so_in_progress_content_frame = CTkFrame(so_zone, fg_color="transparent"); self.so_in_progress_content_frame.pack(fill="x", expand=True, padx=5, pady=(0, 5))
        po_zone = CTkFrame(self.in_progress_scroll_frame, fg_color="#F1F5F9", corner_radius=10); po_zone.grid(row=1, column=0, sticky="ew", padx=10, pady=(5, 10)); po_zone.grid_columnconfigure(0, weight=1)
        CTkLabel(po_zone, text="PO ฉบับร่าง", font=CTkFont(size=16, weight="bold")).pack(anchor="w", padx=15, pady=(10, 0))
        CTkLabel(po_zone, text="(PO ที่คุณสร้างและบันทึกร่างไว้ แต่ยังไม่ได้ส่งอนุมัติ)", font=CTkFont(size=12, slant="italic"), text_color="gray50").pack(anchor="w", padx=15, pady=(0, 10))
        self.po_draft_content_frame = CTkFrame(po_zone, fg_color="transparent"); self.po_draft_content_frame.pack(fill="x", expand=True, padx=5, pady=(0, 5))
        self.rejected_scroll_frame = CTkScrollableFrame(self.rejected_tab, label_text="รายการที่ต้องแก้ไข"); self.rejected_scroll_frame.pack(fill="both", expand=True, padx=5, pady=5)
    
    def on_close(self):
        self.purchasing_screen._update_tasks_badge()
        self.purchasing_screen.tasks_window = None
        self.destroy()

    def load_tasks(self):
        self._load_new_so_tasks()
        self._load_in_progress_tasks()
        self._load_rejected_po_tasks()

    def _search_new_so_tasks(self):
        self.new_so_search_term = self.new_so_search_entry.get().strip()
        self.new_so_current_page = 0
        self._load_new_so_tasks()

    def _new_so_prev_page(self):
        if self.new_so_current_page > 0:
            self.new_so_current_page -= 1
            self._load_new_so_tasks()
        
    def _new_so_next_page(self):
        self.new_so_current_page += 1
        self._load_new_so_tasks()

    def _clear_search_and_refresh(self):
        self.new_so_search_entry.delete(0, 'end')
        self.new_so_search_term = ""
        self.new_so_current_page = 0
        self._load_new_so_tasks()

    def _load_new_so_tasks(self):
        frame = self.new_so_scroll_frame
        for widget in frame.winfo_children(): widget.destroy()

        try:
            base_query = "FROM commissions c JOIN sales_users u ON c.sale_key = u.sale_key WHERE c.status = 'Pending PU' AND c.is_active = 1"
            params = []
            
            if self.new_so_search_term:
                base_query += " AND (c.so_number ILIKE %s OR c.customer_name ILIKE %s)"
                search_like = f"%{self.new_so_search_term}%"
                params.extend([search_like, search_like])

            count_query = f"SELECT COUNT(c.id) {base_query}"
            total_rows = pd.read_sql_query(count_query, self.app_container.pg_engine, params=tuple(params)).iloc[0,0]
            total_pages = (total_rows + self.new_so_rows_per_page - 1) // self.new_so_rows_per_page

            offset = self.new_so_current_page * self.new_so_rows_per_page
            data_query = f"SELECT c.id, c.so_number, c.timestamp, c.customer_name, u.sale_name {base_query} ORDER BY c.timestamp DESC LIMIT %s OFFSET %s"
            final_params = params + [self.new_so_rows_per_page, offset]
            
            df = pd.read_sql_query(data_query, self.app_container.pg_engine, params=tuple(final_params))

            self.new_so_page_label.configure(text=f"หน้า {self.new_so_current_page + 1} / {max(1, total_pages)}")
            self.new_so_prev_button.configure(state="normal" if self.new_so_current_page > 0 else "disabled")
            self.new_so_next_button.configure(state="normal" if self.new_so_current_page < total_pages - 1 else "disabled")

            if df.empty:
                message = "ไม่พบ SO ใหม่" if not self.new_so_search_term else f"ไม่พบผลลัพธ์สำหรับ '{self.new_so_search_term}'"
                CTkLabel(frame, text=message).pack(pady=20)
                return
            
            for _, row in df.iterrows():
                card = CTkFrame(frame, border_width=1, fg_color="#F0FDF4")
                card.pack(fill="x", padx=5, pady=3)
                card.grid_columnconfigure(0, weight=1)

                info_frame = CTkFrame(card, fg_color="transparent")
                info_frame.grid(row=0, column=0, sticky="w", padx=10, pady=5)

                ts = pd.to_datetime(row['timestamp']).strftime("%Y-%m-%d %H:%M") if pd.notna(row['timestamp']) else "N/A"
                info_text = f"SO: {row['so_number']} | ลูกค้า: {row['customer_name']} (ส่งโดย: {row['sale_name']})"

                CTkLabel(info_frame, text=info_text, font=self.label_font, justify="left").pack(anchor="w")
                CTkLabel(info_frame, text=f"เวลาที่ส่ง: {ts}", font=CTkFont(size=11), text_color="gray").pack(anchor="w")

                start_button = CTkButton(card, text="เริ่มสร้าง PO", command=lambda s=row['so_number']: self._select_so_and_close(s))
                start_button.grid(row=0, column=1, sticky="e", padx=10, pady=5)
        
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถโหลดรายการ SO ใหม่ได้: {e}", parent=self)
            traceback.print_exc()
 
    def _return_so_from_task(self, so_number):
        if not messagebox.askyesno("ยืนยัน", f"คุณต้องการส่ง SO: {so_number} กลับไปที่คิวงานใช่หรือไม่?", parent=self):
            return

        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("""
                    UPDATE commissions 
                    SET status = 'Pending PU', user_key = NULL, claim_timestamp = NULL 
                    WHERE so_number = %s AND user_key = %s AND status = 'PO In Progress'
                """, (so_number, self.user_key))
            
            conn.commit()
            messagebox.showinfo("สำเร็จ", f"SO: {so_number} ถูกส่งกลับไปที่คิวงานเรียบร้อยแล้ว", parent=self)
            self.load_tasks()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาด: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)
    
    def _load_in_progress_tasks(self):
        for widget in self.so_in_progress_content_frame.winfo_children(): widget.destroy()
        for widget in self.po_draft_content_frame.winfo_children(): widget.destroy()
        
        conn = self.app_container.get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                so_query = """
                    SELECT c.id, c.so_number, c.timestamp, c.customer_name 
                    FROM commissions c
                    WHERE c.status = 'PO In Progress' AND c.user_key = %s
                    AND NOT EXISTS (
                        SELECT 1 FROM purchase_orders po WHERE po.so_number = c.so_number
                    )
                    ORDER BY c.timestamp DESC
                """
                cursor.execute(so_query, (self.user_key,))
                claimed_sos = cursor.fetchall()

                po_query = """
                    SELECT 
                        po.id, po.timestamp, po.so_number, po.po_number, po.supplier_name,
                        owner.sale_name as owner_name,
                        proxy.sale_name as proxy_name
                    FROM purchase_orders po
                    LEFT JOIN sales_users owner ON po.user_key = owner.sale_key
                    LEFT JOIN sales_users proxy ON po.proxy_user_key = proxy.sale_key
                    WHERE po.user_key = %s AND po.status = 'Draft' 
                    ORDER BY po.timestamp DESC
                """
                cursor.execute(po_query, (self.user_key,))
                draft_pos = cursor.fetchall()

            if not claimed_sos:
                CTkLabel(self.so_in_progress_content_frame, text="ไม่มี SO ที่รอสร้าง PO ใบแรก").pack(pady=10)
            else:
                for so_data in claimed_sos:
                    card = CTkFrame(self.so_in_progress_content_frame, border_width=1)
                    card.pack(fill="x", padx=5, pady=3)
                    card.grid_columnconfigure(0, weight=1)

                    info = f"SO: {so_data['so_number']} - ลูกค้า: {so_data['customer_name']} (ดำเนินการโดย: คุณ)"
                    CTkLabel(card, text=info, font=self.label_font).grid(row=0, column=0, sticky="w", padx=10, pady=5)

                    action_frame = CTkFrame(card, fg_color="transparent")
                    action_frame.grid(row=0, column=1, sticky="e", padx=10, pady=5)

                    return_button = CTkButton(
                        action_frame, 
                        text="คืน SO", 
                        command=lambda s=so_data['so_number']: self._return_so_from_task(s),
                        fg_color="#F97316", hover_color="#EA580C", width=80
                    )
                    return_button.pack(side="left", padx=(0, 5))

                    continue_button = CTkButton(
                        action_frame, 
                        text="ทำต่อ", 
                        command=lambda s=so_data['so_number']: self._continue_so_task(s)
                    )
                    continue_button.pack(side="left")

            if not draft_pos:
                CTkLabel(self.po_draft_content_frame, text="ไม่มี PO ฉบับร่าง").pack(pady=10)
            else:
                for po_data in draft_pos:
                    po_id = po_data['id']
                    card = CTkFrame(self.po_draft_content_frame, border_width=1); card.pack(fill="x", padx=5, pady=3)
                    card.grid_columnconfigure(0, weight=1); card.grid_columnconfigure(1, weight=0)
                    info_frame = CTkFrame(card, fg_color="transparent"); info_frame.grid(row=0, column=0, sticky="w", padx=10, pady=5)
                    action_frame = CTkFrame(card, fg_color="transparent"); action_frame.grid(row=0, column=1, sticky="e", padx=10, pady=5)
                    
                    info = f"SO: {po_data['so_number']} | PO: {po_data['po_number']} | Supplier: {po_data['supplier_name']}"
                    CTkLabel(info_frame, text=info).pack(anchor="w")
                    
                    owner_name = po_data.get('owner_name', 'N/A')
                    proxy_name = po_data.get('proxy_name')

                    if pd.notna(proxy_name) and proxy_name != owner_name:
                        owner_text = f"Owner: {owner_name} (สร้างโดย: {proxy_name})"
                        text_color = "#6D28D9"
                    else:
                        owner_text = f"Owner: {owner_name}"
                        text_color = "gray30"
                    
                    CTkLabel(info_frame, text=owner_text, font=CTkFont(size=12, slant="italic"), text_color=text_color).pack(anchor="w")
                    
                    CTkButton(action_frame, text="แก้ไข", width=60, command=lambda p=po_id: self._edit_and_close(p)).pack(side="left", padx=2)
                    CTkButton(action_frame, text="ส่งอนุมัติ", width=80, fg_color="#16A34A", command=lambda p=po_id: self._submit_draft(p)).pack(side="left", padx=2)
                    CTkButton(action_frame, text="ลบ", width=40, fg_color="#D32F2F", hover_color="#B71C1C", command=lambda p=po_id: self._delete_draft(p)).pack(side="left", padx=2)
                    
                    callback = lambda e, p=po_id: self._edit_and_close(p); card.bind("<Double-1>", callback)
                    for child in card.winfo_children(): child.bind("<Double-1>", callback)
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถโหลดงานที่กำลังดำเนินการได้: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def _load_rejected_po_tasks(self):
        frame = self.rejected_scroll_frame
        for widget in frame.winfo_children(): widget.destroy()
        try:
            query = "SELECT id, timestamp, so_number, po_number, supplier_name, status, rejection_reason FROM purchase_orders WHERE user_key = %s AND status = %s ORDER BY timestamp DESC"
            df = pd.read_sql_query(query, self.app_container.pg_engine, params=(self.user_key, "Rejected"))
            if df.empty: CTkLabel(frame, text="ไม่มีรายการที่ถูกปฏิเสธ").pack(pady=10); return
            
            for index, row in df.iterrows():
                po_id = row['id']
                status_en = row['status']
                # 🟢 ใช้ STATUS_THAI_MAP แปลงสถานะเป็นภาษาไทย
                status_th = STATUS_THAI_MAP.get(status_en, status_en)
                
                card = CTkFrame(frame, border_width=1, fg_color="#FECACA"); card.pack(fill="x", padx=5, pady=3)
                info_frame = CTkFrame(card, fg_color="transparent"); info_frame.pack(fill="x", padx=10, pady=5)
                
                info = f"SO: {row['so_number']} | PO: {row['po_number']} | Supplier: {row['supplier_name']} | สถานะ: {status_th}"
                CTkLabel(info_frame, text=info).pack(anchor="w")
                CTkLabel(info_frame, text=f"Last Update: {row['timestamp']}", font=CTkFont(size=11), text_color="gray50").pack(anchor="w")
                
                if pd.notna(row.get('rejection_reason')):
                    CTkLabel(card, text=f"เหตุผล: {row['rejection_reason']}", text_color="#B91C1C", wraplength=800, justify="left").pack(anchor="w", padx=10, pady=(0,5))
                    
                edit_callback = lambda e, p=po_id: self._edit_and_close(p); card.bind("<Double-1>", edit_callback)
                for child in card.winfo_children(): child.bind("<Double-1>", edit_callback)
        except Exception as e: 
            messagebox.showerror("Error", f"Error loading rejected PO tasks: {e}", parent=self)

    def _select_so_and_close(self, so_number):
        self.purchasing_screen.after(50, lambda: self.purchasing_screen.select_so_from_task(so_number))
        self.on_close()

    def _continue_so_task(self, so_number):
       self.purchasing_screen.so_entry.set(so_number) 
       self.purchasing_screen.after(50, lambda: self.purchasing_screen._on_so_selected(so_number, is_editing=True)) 
       self.on_close()

    def _edit_and_close(self, po_id):
        self.purchasing_screen.after(50, lambda: self.purchasing_screen._load_po_to_edit(po_id))
        self.purchasing_screen.tasks_window = None
        self.destroy()
            
    def _submit_draft(self, po_id):
        if not messagebox.askyesno("ยืนยันการส่ง", "คุณแน่ใจหรือไม่ที่จะส่งรายการนี้เพื่อขออนุมัติ?", icon="question", parent=self): return
        
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                if cur_is_po_paid(cursor, po_id):
                    conn.rollback()
                    messagebox.showwarning("ล็อก — ดูได้อย่างเดียว", LOCK_MSG, parent=self)
                    return
                cursor.execute("UPDATE purchase_orders SET status = 'Pending Approval', approval_status = 'Pending Mgr 1', timestamp = %s WHERE id = %s RETURNING po_number, so_number", (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), po_id))
                po_num_res = cursor.fetchone()
                po_number  = po_num_res[0] if po_num_res else "N/A"
                so_number  = po_num_res[1] if po_num_res else None

                # ── sync commissions.status → 'PO Sent' ───────────────────
                # _save_po() ทำอยู่แล้ว แต่ _submit_draft (ส่งจาก Tasks Window)
                # ลืม update → commission ค้างเป็น 'PO In Progress' แม้ส่ง PO แล้ว
                so_warning = ""
                if so_number:
                    # กฎใหม่: ไม่ดึงสถานะ SO ถอยหลังมั่ว (Paid ไม่แตะ / HR Verified กลับไปรอ HR ตรวจใหม่ + แจ้ง Director/HR)
                    so_status = sync_so_status_after_po_save(
                        cursor, so_number, po_number, False,
                        getattr(self.purchasing_screen, 'user_key', None), detail="ส่ง PO จากหน้างานของฉัน")
                    so_warning = sales_side_warning(so_number, so_status)

                cursor.execute("SELECT sale_key, role FROM sales_users WHERE role IN ('Purchasing Manager', 'Manager', 'Director') AND status = 'Active'")
                managers = cursor.fetchall()

                if not managers:
                    messagebox.showwarning("แจ้งเตือน", "ไม่พบรายชื่อผู้จัดการ (Manager) ในระบบ\nสถานะ PO เปลี่ยนแล้ว แต่จะไม่มีการแจ้งเตือน")

                for sale_key, role in managers:
                     msg = f"PO ใหม่ ({po_number}) รอการอนุมัติจากผู้จัดการ"
                     cursor.execute(
                        "INSERT INTO notifications (user_key_to_notify, message, related_po_id, is_read) VALUES (%s, %s, %s, FALSE)",
                        (sale_key, msg, po_id)
                    )

            conn.commit()
            if so_warning:
                messagebox.showwarning("SO ไม่ได้อยู่ฝั่งจัดซื้อ", so_warning, parent=self)
            self.load_tasks()
            messagebox.showinfo("สำเร็จ", f"ส่ง PO: {po_number} เรียบร้อยแล้ว", parent=self)

        except Exception as e:
            if conn: conn.rollback(); 
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาด: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)
    
    def _delete_draft(self, po_id):
        if not messagebox.askyesno("ยืนยันการลบ", f"คุณแน่ใจหรือไม่ที่จะลบฉบับร่าง ID: {po_id}?", icon="warning", parent=self): return
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("DELETE FROM purchase_orders WHERE id = %s AND status = 'Draft'", (po_id,))
            conn.commit(); self.load_tasks()
        except Exception as e:
            if conn: conn.rollback(); messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการลบ: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)


class ProductManagementWindow(CTkToplevel):
    def __init__(self, master, purchasing_screen_instance):
        super().__init__(master)
        self.purchasing_screen = purchasing_screen_instance
        self.app_container = purchasing_screen_instance.app_container
        self.user_key = purchasing_screen_instance.user_key
        self.label_font = purchasing_screen_instance.label_font
        self.entry_font = purchasing_screen_instance.entry_font

        self.title("จัดการข้อมูลสินค้าหลัก (Product Management)")
        self.geometry("1100x700")
        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._create_widgets()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(20, self.load_products)

        self.transient(master)
        self.grab_set()
        self.after(10, self._center_on_parent)

    def _center_on_parent(self):
        try:
            parent = self.master.winfo_toplevel()
            self.update_idletasks()
            w, h = 1100, 700
            x = parent.winfo_rootx() + (parent.winfo_width()  - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
            self.geometry(f"{w}x{h}+{x}+{y}")
            self.lift()
        except Exception:
            pass

    def on_close(self):
        self.purchasing_screen.product_management_window = None
        self.destroy()
        self.purchasing_screen._load_product_master_data()

    def _create_widgets(self):
        header_frame = CTkFrame(self, fg_color="transparent")
        header_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 5))
        CTkLabel(header_frame, text="จัดการข้อมูลสินค้าหลัก", font=CTkFont(size=18, weight="bold"))\
            .pack(side="left")

        button_frame = CTkFrame(header_frame, fg_color="transparent")
        button_frame.pack(side="right")
        
        CTkButton(button_frame, text="เพิ่มสินค้าใหม่", width=100, command=self._add_product).pack(side="left", padx=5)
        CTkButton(button_frame, text="แก้ไข", width=80, command=self._edit_product).pack(side="left", padx=5)
        CTkButton(button_frame, text="ลบ", width=60, command=self._delete_product, fg_color="#D32F2F", hover_color="#B71C1C").pack(side="left", padx=5)
        
        CTkLabel(button_frame, text="|", font=CTkFont(size=20), text_color="gray").pack(side="left", padx=5)
        
        CTkButton(button_frame, text="📥 Export Excel", width=100, command=self._export_products, 
                  fg_color="#107C41", hover_color="#0B532B").pack(side="left", padx=5)
                  
        CTkButton(button_frame, text="📤 Import Excel", width=100, command=self._import_products, 
                  fg_color="#D97706", hover_color="#B45309").pack(side="left", padx=5)

        CTkButton(button_frame, text="🔄", width=40, command=self.load_products).pack(side="left", padx=5)

        self.search_entry = CTkEntry(self, placeholder_text="ค้นหาสินค้า (รหัส/ชื่อ/หมวดหมู่)", font=self.entry_font)
        self.search_entry.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 5))
        self.search_entry.bind("<KeyRelease>", self._filter_products)

        self.tree_frame = CTkFrame(self, fg_color="transparent")
        self.tree_frame.grid(row=2, column=0, sticky="nsew", padx=10, pady=5)
        self.tree_frame.grid_rowconfigure(0, weight=1)
        self.tree_frame.grid_columnconfigure(0, weight=1)

        columns = ("id", "product_code", "product_name", "category", "warehouse", "price", "weight")
        self.tree = ttk.Treeview(self.tree_frame, columns=columns, show="headings", selectmode="browse")

        self.tree.heading("id", text="ID", anchor="center")
        self.tree.heading("product_code", text="รหัสสินค้า", anchor="center")
        self.tree.heading("product_name", text="ชื่อสินค้า", anchor="center")
        self.tree.heading("category", text="หมวดหมู่", anchor="center")
        self.tree.heading("warehouse", text="คลัง", anchor="center")
        self.tree.heading("price", text="ราคาล่าสุด", anchor="e")
        self.tree.heading("weight", text="นน.ล่าสุด", anchor="e")

        self.tree.column("id", width=50, anchor="center")
        self.tree.column("product_code", width=150, anchor="w")
        self.tree.column("product_name", width=300, anchor="w")
        self.tree.column("category", width=120, anchor="center") 
        self.tree.column("warehouse", width=100, anchor="center")
        self.tree.column("price", width=100, anchor="e")
        self.tree.column("weight", width=100, anchor="e")

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", background="#F5F5F5", foreground="black", rowheight=25, fieldbackground="#F5F5F5")
        style.map('Treeview', background=[('selected', '#3B82F6')])
        style.configure("Treeview.Heading", font=CTkFont(size=12, weight="bold"), background="#E0E0E0", foreground="black")

        # ใช้ grid ให้แถบเลื่อนอยู่ชิดขอบขวาตลอดความสูงตาราง (เดิม pack ตารางก่อน แถบเลื่อนถูกบีบเหลือชิ้นเล็กที่มุมล่างขวา เลื่อนแล้วบั๊ก)
        vsb = ttk.Scrollbar(self.tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

    def load_products(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        conn = self.app_container.get_connection()
        try:
            cursor_query = "SELECT id, product_code, product_name, category, warehouse, last_unit_price, last_weight_per_unit FROM products ORDER BY product_code"
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                cursor.execute(cursor_query)
                products = cursor.fetchall()
                for prod in products:
                    price = f"{prod['last_unit_price']:,.3f}" if prod['last_unit_price'] else "-"
                    weight = f"{prod['last_weight_per_unit']:,.2f}" if prod['last_weight_per_unit'] else "-"
                    
                    self.tree.insert("", "end", values=(
                        prod['id'],
                        prod['product_code'],
                        prod['product_name'],
                        prod['category'] or "-",
                        prod['warehouse'],
                        price,
                        weight
                    ))
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถโหลดข้อมูลสินค้าได้: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

    def _filter_products(self, event):
        search_term = self.search_entry.get().strip().lower()
        for item in self.tree.get_children():
            self.tree.delete(item)

        conn = self.app_container.get_connection()
        try:
            query = """
                SELECT id, product_code, product_name, category, warehouse, last_unit_price, last_weight_per_unit 
                FROM products 
                WHERE LOWER(product_code) LIKE %s OR LOWER(product_name) LIKE %s OR LOWER(COALESCE(category, '')) LIKE %s
                ORDER BY product_code
            """
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                cursor.execute(query, (f"%{search_term}%", f"%{search_term}%", f"%{search_term}%"))
                products = cursor.fetchall()
                for prod in products:
                    price = f"{prod['last_unit_price']:,.3f}" if prod['last_unit_price'] else "-"
                    weight = f"{prod['last_weight_per_unit']:,.2f}" if prod['last_weight_per_unit'] else "-"
                    
                    self.tree.insert("", "end", values=(
                        prod['id'],
                        prod['product_code'],
                        prod['product_name'],
                        prod['category'] or "-", 
                        prod['warehouse'],
                        price,
                        weight
                    ))
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถค้นหาข้อมูลสินค้าได้: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def _export_products(self):
        try:
            conn = self.app_container.get_connection()
            query = "SELECT id, product_code, product_name, category, warehouse, last_unit_price, last_weight_per_unit FROM products ORDER BY product_code"
            df = pd.read_sql_query(query, conn)
            
            if df.empty:
                messagebox.showinfo("ไม่มีข้อมูล", "ไม่พบข้อมูลสินค้าที่จะ Export", parent=self)
                return

            df.rename(columns={
                'id': 'System_ID',
                'product_code': 'รหัสสินค้า',
                'product_name': 'ชื่อสินค้า',
                'category': 'หมวดหมู่', 
                'warehouse': 'คลัง',
                'last_unit_price': 'ราคาล่าสุด',
                'last_weight_per_unit': 'น้ำหนักล่าสุด'
            }, inplace=True)

            default_filename = f"products_master_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                title="บันทึกไฟล์ข้อมูลสินค้า",
                initialfile=default_filename,
                parent=self
            )

            if save_path:
                df.to_excel(save_path, index=False)
                messagebox.showinfo("สำเร็จ", f"Export ข้อมูลสินค้าเรียบร้อยแล้วที่:\n{save_path}\n\n*ห้ามแก้ไขคอลัมน์ System_ID หากต้องการอัปเดตข้อมูลเดิม*", parent=self)
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถ Export ได้: {e}", parent=self)
        finally:
             if conn: self.app_container.release_connection(conn)

    def _import_products(self):
        file_path = filedialog.askopenfilename(
            title="เลือกไฟล์ Excel ข้อมูลสินค้า",
            filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv")],
            parent=self
        )
        
        if not file_path:
            return

        conn = None
        try:
            if file_path.endswith('.csv'):
                df = pd.read_csv(file_path)
            else:
                df = pd.read_excel(file_path)
            
            column_map = {
                'System_ID': 'id', 'id': 'id', 'ID': 'id',
                'รหัสสินค้า': 'product_code', 'product_code': 'product_code', 'code': 'product_code',
                'ชื่อสินค้า': 'product_name', 'product_name': 'product_name', 'name': 'product_name',
                'หมวดหมู่': 'category', 'หมวดสินค้า': 'category', 'category': 'category', 
                'คลัง': 'warehouse', 'warehouse': 'warehouse',
                'ราคาล่าสุด': 'last_unit_price', 'last_unit_price': 'last_unit_price', 'price': 'last_unit_price',
                'น้ำหนักล่าสุด': 'last_weight_per_unit', 'last_weight_per_unit': 'last_weight_per_unit', 'weight': 'last_weight_per_unit'
            }
            
            df.columns = [str(c).strip() for c in df.columns]
            rename_dict = {}
            for col in df.columns:
                if col in column_map:
                    rename_dict[col] = column_map[col]
            
            df.rename(columns=rename_dict, inplace=True)
            
            if 'product_code' not in df.columns or 'product_name' not in df.columns:
                messagebox.showerror("รูปแบบไฟล์ไม่ถูกต้อง", "ไฟล์ต้องมีคอลัมน์ 'รหัสสินค้า' และ 'ชื่อสินค้า' เป็นอย่างน้อย", parent=self)
                return

            df['product_code'] = df['product_code'].astype(str).str.strip()
            df['product_name'] = df['product_name'].astype(str).str.strip()
            
            if 'category' in df.columns:
                df['category'] = df['category'].fillna('').astype(str).str.strip()
            else:
                df['category'] = ''

            if 'warehouse' in df.columns:
                df['warehouse'] = df['warehouse'].fillna('').astype(str).str.strip()
            else:
                df['warehouse'] = ''
            
            if 'last_unit_price' in df.columns:
                df['last_unit_price'] = pd.to_numeric(df['last_unit_price'], errors='coerce').fillna(0)
            else: df['last_unit_price'] = 0
            
            if 'last_weight_per_unit' in df.columns:
                df['last_weight_per_unit'] = pd.to_numeric(df['last_weight_per_unit'], errors='coerce').fillna(0)
            else: df['last_weight_per_unit'] = 0

            if not messagebox.askyesno("ยืนยันการนำเข้า", f"พบข้อมูล {len(df)} รายการ\nต้องการนำเข้าและอัปเดตข้อมูลหรือไม่?", parent=self):
                return

            conn = self.app_container.get_connection()
            with conn.cursor() as cursor:
                updated_count = 0
                inserted_count = 0
                skipped_count = 0
                
                for _, row in df.iterrows():
                    code = str(row.get('product_code', '')).strip()
                    name = str(row.get('product_name', '')).strip()
                    
                    if not code or not name or str(code).lower() == 'nan' or str(name).lower() == 'nan': 
                        continue
                    
                    cat = str(row.get('category', '')).strip()
                    if str(cat).lower() == 'nan': cat = ''
                        
                    wh = str(row.get('warehouse', '')).strip()
                    if str(wh).lower() == 'nan': wh = ''
                        
                    try: price = float(str(row.get('last_unit_price', 0)).replace(',', ''))
                    except: price = 0.0
                        
                    try: weight = float(str(row.get('last_weight_per_unit', 0)).replace(',', ''))
                    except: weight = 0.0
                        
                    row_id = row.get('id')

                    cursor.execute("SELECT id FROM products WHERE product_code = %s", (code,))
                    existing_by_code = cursor.fetchone()

                    target_id = None
                    if pd.notna(row_id) and str(row_id).strip() != "" and str(row_id).lower() != "nan":
                        try: target_id = int(float(row_id))
                        except: pass

                    if target_id:
                        if existing_by_code and existing_by_code[0] != target_id:
                            print(f"Skipped: รหัส {code} ซ้ำกับสินค้าอื่นในระบบ")
                            skipped_count += 1
                            continue
                            
                        cursor.execute("""
                            UPDATE products 
                            SET product_code = %s, product_name = %s, category = %s, warehouse = %s, last_unit_price = %s, last_weight_per_unit = %s, last_updated = NOW()
                            WHERE id = %s
                        """, (code, name, cat, wh, price, weight, target_id))
                        updated_count += 1
                        
                    else:
                        if existing_by_code:
                            cursor.execute("""
                                UPDATE products 
                                SET product_name = %s, category = %s, warehouse = %s, last_unit_price = %s, last_weight_per_unit = %s, last_updated = NOW()
                                WHERE id = %s
                            """, (name, cat, wh, price, weight, existing_by_code[0]))
                            updated_count += 1
                        else:
                            cursor.execute("""
                                INSERT INTO products (product_code, product_name, category, warehouse, last_unit_price, last_weight_per_unit, last_updated)
                                VALUES (%s, %s, %s, %s, %s, %s, NOW())
                            """, (code, name, cat, wh, price, weight))
                            inserted_count += 1
                
                conn.commit()
                
                msg = f"นำเข้าข้อมูลเรียบร้อยแล้ว\n- เพิ่มใหม่: {inserted_count} รายการ\n- อัปเดต: {updated_count} รายการ"
                if skipped_count > 0:
                    msg += f"\n\n⚠️ ข้ามรายการที่มีรหัสซ้ำ (ติด Error): {skipped_count} รายการ"
                
                messagebox.showinfo("สำเร็จ", msg, parent=self)
                self.load_products()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Error", f"เกิดข้อผิดพลาดในการนำเข้า: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

    def _add_product(self):
        ProductEditDialog(self, product_data=None, pm_window=self)

    def _edit_product(self):
        selected_item = self.tree.focus()
        if not selected_item:
            messagebox.showwarning("เลือกสินค้า", "กรุณาเลือกสินค้าที่ต้องการแก้ไข", parent=self)
            return

        values = self.tree.item(selected_item, 'values')
        product_id = values[0]

        conn = self.app_container.get_connection()
        try:
            cursor_query = "SELECT id, product_code, product_name, category, warehouse FROM products WHERE id = %s"
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                cursor.execute(cursor_query, (product_id,))
                product_data = cursor.fetchone()
                if product_data:
                    ProductEditDialog(self, product_data=product_data, pm_window=self)
                else:
                    messagebox.showerror("ข้อผิดพลาด", "ไม่พบข้อมูลสินค้าที่เลือก", parent=self)
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถดึงข้อมูลสินค้าเพื่อแก้ไขได้: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def _delete_product(self):
        selected_item = self.tree.focus()
        if not selected_item:
            messagebox.showwarning("เลือกสินค้า", "กรุณาเลือกสินค้าที่ต้องการลบ", parent=self)
            return

        values = self.tree.item(selected_item, 'values')
        product_id = values[0]
        product_code = values[1]
        product_name = values[2]

        if not messagebox.askyesno("ยืนยันการลบ", f"คุณแน่ใจหรือไม่ที่จะลบสินค้า '{product_code} - {product_name}'?", icon="warning", parent=self):
            return

        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("DELETE FROM products WHERE id = %s", (product_id,))
                conn.commit()
                messagebox.showinfo("สำเร็จ", f"ลบสินค้า '{product_code}' เรียบร้อยแล้ว", parent=self)
                self.load_products()
        except psycopg2.Error as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"ไม่สามารถลบสินค้าได้: {e}\nอาจมีข้อมูล PO อ้างอิงถึงสินค้านี้", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)


class CategoryManagementDialog(CTkToplevel):
    def __init__(self, master, app_container, on_update_callback=None):
        super().__init__(master)
        self.app_container = app_container
        self.on_update_callback = on_update_callback
        
        self.title("จัดการหมวดหมู่สินค้า")
        self.geometry("400x500")
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        top_frame = CTkFrame(self, fg_color="transparent")
        top_frame.grid(row=0, column=0, padx=10, pady=10, sticky="ew")
        
        self.new_cat_entry = CTkEntry(top_frame, placeholder_text="พิมพ์ชื่อหมวดหมู่ใหม่...")
        self.new_cat_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        self.new_cat_entry.bind("<Return>", lambda e: self._add_category())
        
        CTkButton(top_frame, text="เพิ่ม", width=60, command=self._add_category).pack(side="left")

        self.tree_frame = CTkFrame(self)
        self.tree_frame.grid(row=1, column=0, padx=10, pady=5, sticky="nsew")
        self.tree_frame.grid_columnconfigure(0, weight=1)
        self.tree_frame.grid_rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(self.tree_frame, columns=("id", "name"), show="headings", selectmode="browse")
        self.tree.heading("id", text="ID")
        self.tree.heading("name", text="ชื่อหมวดหมู่")
        self.tree.column("id", width=50, anchor="center")
        self.tree.column("name", width=300, anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")

        vsb = ttk.Scrollbar(self.tree_frame, orient="vertical", command=self.tree.yview)
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=vsb.set)

        btn_frame = CTkFrame(self, fg_color="transparent")
        btn_frame.grid(row=2, column=0, padx=10, pady=10)
        CTkButton(btn_frame, text="ลบหมวดหมู่ที่เลือก", fg_color="#D32F2F", hover_color="#B71C1C", command=self._delete_category).pack()

        self._load_categories()

        self.transient(master)
        self.grab_set()

    def _load_categories(self):
        for item in self.tree.get_children(): self.tree.delete(item)
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("SELECT id, category_name FROM product_categories ORDER BY category_name")
                for row in cursor.fetchall():
                    self.tree.insert("", "end", values=(row[0], row[1]))
        except Exception as e: 
            messagebox.showerror("Error", str(e), parent=self)
        finally: 
            if conn:
                self.app_container.release_connection(conn)

    def _add_category(self):
        new_cat = self.new_cat_entry.get().strip()
        if not new_cat: return
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("INSERT INTO product_categories (category_name) VALUES (%s) ON CONFLICT DO NOTHING", (new_cat,))
            conn.commit()
            self.new_cat_entry.delete(0, 'end')
            self._load_categories()
            if self.on_update_callback: self.on_update_callback()
        except Exception as e: 
            messagebox.showerror("Error", str(e), parent=self)
        finally: 
            if conn:
                self.app_container.release_connection(conn)

    def _delete_category(self):
        selected = self.tree.focus()
        if not selected: return
        cat_id = self.tree.item(selected, 'values')[0]
        cat_name = self.tree.item(selected, 'values')[1]

        if not messagebox.askyesno("ยืนยัน", f"ต้องการลบหมวดหมู่ '{cat_name}' ใช่หรือไม่?", parent=self): return
        
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("DELETE FROM product_categories WHERE id = %s", (cat_id,))
            conn.commit()
            self._load_categories()
            if self.on_update_callback: self.on_update_callback()
        except Exception as e: 
            messagebox.showerror("Error", f"ไม่สามารถลบได้ (อาจมีสินค้าใช้งานอยู่):\n{e}", parent=self)
        finally: 
            if conn:
                self.app_container.release_connection(conn)

class ProductEditDialog(CTkToplevel):
    def __init__(self, master, product_data, pm_window):
        super().__init__(master)
        self.pm_window = pm_window
        self.app_container = pm_window.app_container
        self.product_data = product_data
        self.editing_mode = product_data is not None
        
        self.title("แก้ไขข้อมูลสินค้า" if self.editing_mode else "เพิ่มสินค้าใหม่")
        self.geometry("500x320")
        self.grid_columnconfigure(1, weight=1)

        self.category_list = ["วัสดุอื่นๆ"]

        self._create_widgets()
        self._load_categories_from_db()

        if self.editing_mode:
            self._populate_form()

        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.transient(master)
        self.grab_set()
        self.after(10, self._center_on_parent)

    def _center_on_parent(self):
        try:
            parent = self.master.winfo_toplevel()
            self.update_idletasks()
            w, h = 500, 320
            x = parent.winfo_rootx() + (parent.winfo_width()  - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
            self.geometry(f"{w}x{h}+{x}+{y}")
            self.lift()
        except Exception:
            pass

    def on_close(self):
        self.destroy()

    def _load_categories_from_db(self):
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("SELECT category_name FROM product_categories ORDER BY category_name")
                rows = cursor.fetchall()
                if rows:
                    self.category_list = [r[0] for r in rows]
                
            if hasattr(self, 'category_menu'):
                self.category_menu.configure(values=self.category_list)
                if not self.editing_mode and self.category_list:
                    self.category_var.set(self.category_list[0])
                    
        except Exception as e:
            print(f"Error loading categories: {e}")
        finally:
            if conn: self.app_container.release_connection(conn)

    def _open_category_manager(self):
        CategoryManagementDialog(self, self.app_container, on_update_callback=self._load_categories_from_db)

    @staticmethod
    def _bind_thai_clipboard(entry_widget):
        """แก้ปัญหา Ctrl+C/V/X/A เมื่อคีบอร์ดเป็นภาษาไทย — ใช้ keycode แทน char"""
        def _on_ctrl(event):
            kc = event.keycode
            w  = event.widget
            if kc == 86:   # V — Paste
                try:
                    clip = w.clipboard_get()
                    try: w.delete(tk.SEL_FIRST, tk.SEL_LAST)
                    except Exception: pass
                    w.insert(tk.INSERT, clip)
                except Exception: pass
                return "break"
            elif kc == 67:  # C — Copy
                try:
                    w.clipboard_clear(); w.clipboard_append(w.selection_get())
                except Exception: pass
                return "break"
            elif kc == 88:  # X — Cut
                try:
                    w.clipboard_clear(); w.clipboard_append(w.selection_get())
                    w.delete(tk.SEL_FIRST, tk.SEL_LAST)
                except Exception: pass
                return "break"
            elif kc == 65:  # A — Select All
                w.select_range(0, tk.END)
                return "break"
        entry_widget.bind("<Control-KeyPress>", _on_ctrl, add="+")

    def _create_widgets(self):
        row = 0
        CTkLabel(self, text="รหัสสินค้า:").grid(row=row, column=0, padx=10, pady=5, sticky="w")
        self.product_code_entry = CTkEntry(self)
        self.product_code_entry.grid(row=row, column=1, columnspan=2, padx=10, pady=5, sticky="ew")
        self._bind_thai_clipboard(self.product_code_entry._entry)
        row += 1

        CTkLabel(self, text="ชื่อสินค้า:").grid(row=row, column=0, padx=10, pady=5, sticky="w")
        self.product_name_entry = CTkEntry(self)
        self.product_name_entry.grid(row=row, column=1, columnspan=2, padx=10, pady=5, sticky="ew")
        self._bind_thai_clipboard(self.product_name_entry._entry)
        row += 1

        CTkLabel(self, text="หมวดหมู่:").grid(row=row, column=0, padx=10, pady=5, sticky="w")
        self.category_var = tk.StringVar(value="วัสดุอื่นๆ")
        self.category_menu = CTkComboBox(self, variable=self.category_var, values=self.category_list)
        self.category_menu.grid(row=row, column=1, padx=10, pady=5, sticky="ew")
        
        CTkButton(self, text="⚙️ จัดการหมวดหมู่", width=100, fg_color="#64748B", hover_color="#475569", 
                  command=self._open_category_manager).grid(row=row, column=2, padx=(0, 10), pady=5)
        row += 1

        CTkLabel(self, text="คลัง:").grid(row=row, column=0, padx=10, pady=5, sticky="w")
        self.warehouse_entry = CTkEntry(self)
        self.warehouse_entry.grid(row=row, column=1, columnspan=2, padx=10, pady=5, sticky="ew")
        self._bind_thai_clipboard(self.warehouse_entry._entry)
        row += 1

        save_button_text = "บันทึกการแก้ไข" if self.editing_mode else "เพิ่มสินค้า"
        CTkButton(self, text=save_button_text, command=self._save_product).grid(row=row, column=0, columnspan=3, pady=20)

    def _populate_form(self):
        if self.product_data:
            self.product_code_entry.insert(0, self.product_data.get('product_code') or '')
            self.product_name_entry.insert(0, self.product_data.get('product_name') or '')
            
            cat_val = self.product_data.get('category')
            if cat_val:
                self.category_var.set(cat_val)
                if cat_val not in self.category_list:
                    self.category_list.append(cat_val)
                    self.category_menu.configure(values=self.category_list)
                    
            self.warehouse_entry.insert(0, self.product_data.get('warehouse') or '')

    def _save_product(self):
        code = self.product_code_entry.get().strip()
        name = self.product_name_entry.get().strip()
        category = self.category_var.get().strip() 
        warehouse = self.warehouse_entry.get().strip()
        
        if not code or not name:
            messagebox.showwarning("ข้อมูลไม่ครบ", "กรุณากรอกรหัสและชื่อสินค้า", parent=self)
            return

        conn = self.app_container.get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                if self.editing_mode:
                    product_id = self.product_data['id']
                    
                    cursor.execute("SELECT id FROM products WHERE product_code = %s AND id != %s", (code, product_id))
                    if cursor.fetchone():
                        messagebox.showerror("ข้อมูลซ้ำ", f"รหัสสินค้า '{code}' มีอยู่ในระบบแล้ว", parent=self)
                        return

                    cursor.execute("""
                        UPDATE products 
                        SET product_code = %s, product_name = %s, category = %s, warehouse = %s, last_updated = %s
                        WHERE id = %s
                    """, (code, name, category, warehouse, datetime.now(), product_id))
                    
                    messagebox.showinfo("สำเร็จ", f"อัปเดตสินค้า '{name}' เรียบร้อยแล้ว", parent=self)
                else:
                    cursor.execute("SELECT id FROM products WHERE product_code = %s", (code,))
                    if cursor.fetchone():
                        messagebox.showerror("ข้อมูลซ้ำ", "รหัสสินค้านี้มีอยู่ในระบบแล้ว", parent=self)
                        return
                        
                    cursor.execute("""
                        INSERT INTO products (product_code, product_name, category, warehouse, last_updated)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (code, name, category, warehouse, datetime.now()))
                    messagebox.showinfo("สำเร็จ", f"เพิ่มสินค้าใหม่ '{name}' เรียบร้อยแล้ว", parent=self)

            conn.commit()
            self.pm_window.load_products()
            # 🟢 Express mode: ไม่ปิด popup ให้ user เพิ่มสินค้าต่อได้เลย
            # ปิดด้วย X มุมบนเท่านั้น (on_close ถูกเรียกเฉพาะตอน edit)
            if self.editing_mode:
                self.on_close()
            
        except psycopg2.Error as db_error:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการบันทึกข้อมูล: {db_error}", parent=self)
        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Error", f"เกิดข้อผิดพลาดที่ไม่คาดคิด: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

class PurchasingScreen(CTkFrame):
    PO_PREFIXES = ("PO", "ST", "MT")      # ชนิดเลขที่เอกสารที่เลือกได้ในฟอร์มสั่งซื้อ
    ITEM_STATUSES = ("Stock", "Trade", "MT")   # สถานะรายการสินค้า (MT = สินค้าสั่งผลิต)

    
    def __init__(self, master, app_container, user_key=None, user_name=None, user_role=None, initial_so_number=None):
        self.master = master
        self.app_container = app_container
        self.user_key, self.user_name = user_key, user_name
        self.user_role = user_role
        self.theme = self.app_container.THEME["purchasing"]
        self.sale_theme = self.app_container.THEME["sale"]
        self.async_helper = SimpleAsyncHelper(self)

        self.is_running = True

        super().__init__(master, corner_radius=0, fg_color="#EDE9FE")
        self.shipping_to_stock_vat_var = tk.StringVar(value="VAT")
        self.shipping_to_site_vat_var = tk.StringVar(value="VAT")
        self.shipping_to_stock_wht_var = tk.StringVar(value="ไม่มีหัก")
        self.shipping_to_site_wht_var = tk.StringVar(value="ไม่มีหัก")
        self.shipping_to_stock_wht_display_var = tk.StringVar(value="0.00")
        self.shipping_to_site_wht_display_var = tk.StringVar(value="0.00")
        
        self.cutting_vat_var = tk.StringVar(value="CASH") 
        self.cutting_wht_var = tk.StringVar(value="No")
        self.cutting_vat_display_var = tk.StringVar(value="0.00")
        self.cutting_wht_display_var = tk.StringVar(value="0.00")
        self.cutting_total_display_var = tk.StringVar(value="0.00")
        
        self.dropdown_style = {
            "fg_color": "white",
            "text_color": "black",
            "button_color": self.sale_theme.get("primary", "#3B82F6"),
            "button_hover_color": "#2563EB"
        }
        
        self.label_font = CTkFont(size=14, weight="bold", family="Roboto"); self.entry_font = CTkFont(size=14, family="Roboto"); self.header_font_table = CTkFont(size=14, weight="bold", family="Roboto")
        self.product_rows = []; self.payment_entries = {}
        self.editing_po_id, self.pg_engine = None, self.app_container.pg_engine
        self.current_commission_data = None
        
        self.supplier_completion_data = []
        self.product_completion_data = []

        self.supplier_data_map, self.supplier_display_list = {}, []
        self.editing_supplier_id = None
        self.product_data_map = {}; self.product_display_list = []
        self.po_mode_var = tk.StringVar(value="Single-PO")
        
        self.payment1_percent_var = tk.StringVar(value="ระบุยอดเอง")
        self.payment2_percent_var = tk.StringVar(value="ระบุยอดเอง")
        self.total_deposit_var = tk.StringVar(value="0.00")
        self.balance_due_var = tk.StringVar(value="0.00")
        
        self.sales_data_popup = None
        self.so_form_widgets = {}
        self._so_create_string_vars()
        self.shipping_to_stock_vat_display_var = tk.StringVar(value="0.00")
        self.shipping_to_site_vat_display_var = tk.StringVar(value="0.00")
        self.tasks_window = None
        self.product_management_window = None
        self.polling_job_id = None
        
        self.grid_columnconfigure(0, weight=1); self.grid_rowconfigure(1, weight=1)

        self._create_header()

        self.tab_view = CTkTabview(self, text_color="black", command=self._on_tab_changed)
        self.tab_view.grid(row=1, column=0, sticky="nsew", padx=10, pady=10)

        self.tab_view.add("สร้างใบสั่งซื้อ (PO)")
        self.po_pane = self.tab_view.tab("สร้างใบสั่งซื้อ (PO)")
        self.po_pane.grid_rowconfigure(0, weight=1)
        self.po_pane.grid_columnconfigure(0, weight=1)
        
        self._create_po_form_layout(self.po_pane)
        
        if self.user_role != "Purchasing Manager":      # ผู้จัดการมีแท็บนี้ที่หน้าหลักของตัวเองแล้ว
            self.tab_view.add("ติดตามส่งของ")
            PurchasingTrackingView(self.tab_view.tab("ติดตามส่งของ"), self.app_container).pack(fill="both", expand=True)

        self.tab_view.add("Daily Report")
        report_tab = self.tab_view.tab("Daily Report")
        report_tab.grid_columnconfigure(0, weight=1)
        report_tab.grid_rowconfigure(0, weight=1)
        
        # Daily Report: กระดานงานจัดซื้อ (ใหม่ ตามต้นแบบของ PM) + รายงานเดิม (ตารางเต็ม) แยก 2 แท็บย่อย
        report_inner = CTkTabview(report_tab, text_color="black")
        report_inner.pack(fill="both", expand=True)
        report_inner.add("กระดานงานจัดซื้อ (ใหม่)")
        report_inner.add("รายงานเดิม")
        board_tab = report_inner.tab("กระดานงานจัดซื้อ (ใหม่)")
        board_tab.grid_columnconfigure(0, weight=1)
        board_tab.grid_rowconfigure(0, weight=1)
        self.daily_board = PurchasingDailyBoard(board_tab, self.app_container)
        self.daily_board.grid(row=0, column=0, sticky="nsew")
        old_tab = report_inner.tab("รายงานเดิม")
        old_tab.grid_columnconfigure(0, weight=1)
        old_tab.grid_rowconfigure(0, weight=1)
        self.daily_report = DailyReportWidget(old_tab, self.app_container)
        self.daily_report.pack(fill="both", expand=True)

        self.tab_view.add("เทียบราคา (Cost Benchmark)")
        benchmark_tab = self.tab_view.tab("เทียบราคา (Cost Benchmark)")
        benchmark_tab.grid_columnconfigure(0, weight=1)
        benchmark_tab.grid_rowconfigure(0, weight=1)
        
        self.cost_benchmark_view = CostBenchmarkScreen(benchmark_tab, self.app_container)
        self.cost_benchmark_view.pack(fill="both", expand=True)
        # เก็บ reference ไว้ที่ app_container เพื่อให้แท็บอื่น (เช่น SLA) เรียก refresh ได้โดยตรง
        self.app_container.cost_benchmark_view = self.cost_benchmark_view

        self.tab_view.add("Dashboard เทียบราคา")
        dashboard_cost_tab = self.tab_view.tab("Dashboard เทียบราคา")
        dashboard_cost_tab.grid_columnconfigure(0, weight=1)
        dashboard_cost_tab.grid_rowconfigure(0, weight=1)
        
        self.dashboard_cost_view = DashboardCostScreen(dashboard_cost_tab, self.app_container)
        self.dashboard_cost_view.pack(fill="both", expand=True)
        self.app_container.dashboard_cost_view = self.dashboard_cost_view

        self.tab_view.add("Super Supplier List")
        ssl_tab = self.tab_view.tab("Super Supplier List")
        ssl_tab.grid_columnconfigure(0, weight=1)
        ssl_tab.grid_rowconfigure(0, weight=1)
        SuperSupplierTab(master=ssl_tab, app_container=self.app_container).grid(row=0, column=0, sticky="nsew")

        # Markup Guide — ฝั่งจัดซื้อทั่วไปดูได้อย่างเดียว แก้ไขได้เฉพาะผู้จัดการฝ่ายจัดซื้อ
        self.tab_view.add("Markup Guide")
        markup_guide_tab = self.tab_view.tab("Markup Guide")
        markup_guide_tab.grid_columnconfigure(0, weight=1)
        markup_guide_tab.grid_rowconfigure(0, weight=1)
        MarkupGuideTab(markup_guide_tab, app_container=self.app_container,
                        user_role=self.user_role, user_key=self.user_key).grid(row=0, column=0, sticky="nsew")

        self._load_supplier_data()
        self._load_product_master_data()

        self._poll_and_update_tasks_badge()
        self.bind("<Destroy>", self._on_destroy)
        
    def _open_transport_manager(self):
        try:
            from history_windows import TransportPOSearchDialog
            TransportPOSearchDialog(self, self.app_container)
        except ImportError:
            messagebox.showerror("Error", "ไม่พบโมดูล TransportPOSearchDialog", parent=self)
        except Exception as e:
            print(traceback.format_exc())
            messagebox.showerror("Error", f"เกิดข้อผิดพลาด: {e}", parent=self)
    
    def _edit_so_number(self):
        if not self.current_commission_data:
            messagebox.showwarning("ยังไม่ได้เลือก SO", "กรุณาเลือก SO ที่ต้องการแก้ไขก่อน", parent=self)
            return

        old_so_number = self.current_commission_data.get('so_number')
        record_id = self.current_commission_data.get('id')

        dialog = CTkInputDialog(text=f"กรุณาใส่เลข SO ใหม่สำหรับ '{old_so_number}':", title="แก้ไขเลขที่ Sales Order")
        new_so_number = dialog.get_input()

        if not new_so_number or not new_so_number.strip():
            return
        
        new_so_number = new_so_number.strip().upper()
        if new_so_number == old_so_number:
            return

        if not messagebox.askyesno("ยืนยัน", f"คุณต้องการเปลี่ยนเลข SO จาก '{old_so_number}' เป็น '{new_so_number}' ใช่หรือไม่?\n\n(PO ทั้งหมดที่เกี่ยวข้องกับ SO นี้จะถูกอัปเดตด้วย)", parent=self):
            return

        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("SELECT id FROM commissions WHERE so_number = %s AND is_active = 1", (new_so_number,))
                if cursor.fetchone():
                    raise ValueError(f"เลขที่ SO '{new_so_number}' นี้มีอยู่แล้วในระบบ ไม่สามารถใช้ซ้ำได้")

                cursor.execute("UPDATE commissions SET so_number = %s WHERE id = %s", (new_so_number, record_id))
                cursor.execute("UPDATE purchase_orders SET so_number = %s WHERE so_number = %s", (new_so_number, old_so_number))

            conn.commit()
            messagebox.showinfo("สำเร็จ", "แก้ไขเลขที่ SO เรียบร้อยแล้ว", parent=self)
            
            self.handle_clear_button_press(confirm=False)
            self._refresh_so_list()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("เกิดข้อผิดพลาด", str(e), parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def _cancel_so_record(self):
        if not self.current_commission_data:
            messagebox.showwarning("ยังไม่ได้เลือก SO", "กรุณาเลือก SO ที่ต้องการยกเลิกก่อน", parent=self)
            return
            
        so_number = self.current_commission_data.get('so_number')
        record_id = self.current_commission_data.get('id')
        
        msg = (f"คุณต้องการยกเลิก SO: '{so_number}' ใช่หรือไม่?\n\n"
               "การกระทำนี้จะเปลี่ยนสถานะ SO เป็น 'Cancelled' และซ่อนจากคิวงานปกติ "
               "รวมถึงยกเลิก PO ที่เกี่ยวข้องทั้งหมดด้วย\n\n**การกระทำนี้ไม่สามารถย้อนกลับได้**")

        if not messagebox.askyesno("ยืนยันการยกเลิก SO", msg, icon="warning", parent=self):
            return

        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                # ── เช็คก่อนว่ามี PO ที่ Approved อยู่ไหม ──────────────────
                cursor.execute("""
                    SELECT COUNT(*) FROM purchase_orders
                    WHERE so_number = %s AND status = 'Approved'
                """, (so_number,))
                approved_count = cursor.fetchone()[0]
                if approved_count > 0:
                    messagebox.showwarning(
                        "ไม่สามารถยกเลิกได้",
                        f"SO: '{so_number}' มี PO ที่อนุมัติแล้ว {approved_count} ใบ\n"
                        "กรุณาติดต่อ Manager เพื่อยกเลิก PO ก่อน",
                        parent=self)
                    return
                # ────────────────────────────────────────────────────────────

                cursor.execute("UPDATE commissions SET status = 'Cancelled by PU', is_active = 0 WHERE id = %s", (record_id,))
                cursor.execute("UPDATE purchase_orders SET status = 'Cancelled' WHERE so_number = %s", (so_number,))

            conn.commit()
            messagebox.showinfo("สำเร็จ", f"ยกเลิก SO: '{so_number}' เรียบร้อยแล้ว", parent=self)

            self.handle_clear_button_press(confirm=False)
            self._refresh_so_list()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการยกเลิก SO: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def _lookup_so_details(self):
        dialog = CTkInputDialog(text="กรุณาใส่ SO Number ที่ต้องการค้นหา:", title="ค้นหาข้อมูล Sales Order")
        so_to_find = dialog.get_input()

        if so_to_find and so_to_find.strip():
            SOFinderDialog(master=self, so_number=so_to_find.strip().upper())
            
        elif so_to_find is not None:
            messagebox.showwarning("ข้อมูลไม่ครบถ้วน", "กรุณากรอก SO Number", parent=self)

    def _refresh_so_list(self):
        print("Refreshing SO ComboBox list...")
        new_so_list = self._get_commission_so_numbers_formatted()
        
        if hasattr(self, 'so_entry') and isinstance(self.so_entry, CTkComboBox):
            self.so_entry.configure(values=new_so_list)
            self.so_entry.set("") 
            messagebox.showinfo("รีเฟรช", f"อัปเดตรายการ SO เรียบร้อยแล้ว\nพบ {len(new_so_list) - 1} รายการที่พร้อมดำเนินการ", parent=self)
        else:
            messagebox.showwarning("ผิดพลาด", "ไม่สามารถรีเฟรชรายการได้ Widget ไม่ถูกต้อง", parent=self)
            
    def _get_commission_so_numbers_formatted(self):
        try:
            query = """
                SELECT c.so_number, c.customer_name, u.sale_name
                FROM commissions c
                JOIN sales_users u ON c.sale_key = u.sale_key
                WHERE (c.status = 'Pending PU' OR (c.status = 'PO In Progress' AND c.user_key = %s)) 
                AND c.is_active = 1 
                ORDER BY c.timestamp DESC
            """
            df = pd.read_sql_query(query, self.pg_engine, params=(self.user_key,))
            
            if df.empty:
                return [""]

            formatted_list = [""] 
            MAX_CUST_NAME_LEN = 35 

            for _, row in df.iterrows():
                so = row['so_number']
                cust = str(row['customer_name'] or '')
                sale = str(row.get('sale_name') or 'N/A')

                if len(cust) > MAX_CUST_NAME_LEN:
                    cust = cust[:MAX_CUST_NAME_LEN] + "..."
                
                display_string = f"{so} | {cust} (เซลส์: {sale})"
                formatted_list.append(display_string)
            
            return formatted_list
        except Exception as e:
            print(f"Error fetching SO list for ComboBox: {e}")
            return [""]

    def sync_transport_cost_to_po(self, so_number):
        if not so_number:
            return

        if "|" in so_number:
            so_number = so_number.split("|")[0].strip()

        print(f"DEBUG: Syncing transport cost for SO: {so_number}")
        
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("""
                    SELECT shipping_cost, relocation_cost 
                    FROM commissions 
                    WHERE so_number = %s AND is_active = 1 
                    LIMIT 1
                """, (so_number,))
                
                result = cursor.fetchone()
                
                if result:
                    shipping_site_val = result[0] or 0.0
                    relocation_stock_val = result[1] or 0.0
                    
                    print(f"DEBUG: Found info -> Site: {shipping_site_val}, Stock: {relocation_stock_val}")

                    if hasattr(self, 'shipping_to_site_cost_entry'):
                        current_val = self.shipping_to_site_cost_entry.get()
                        if not current_val or utils.convert_to_float(current_val) == 0:
                            utils.set_entry_text(self.shipping_to_site_cost_entry, f"{shipping_site_val:.2f}")
                            if shipping_site_val > 0 and hasattr(self, 'shipping_to_site_type_var'):
                                self.shipping_to_site_type_var.set("Aplus Logistic") 

                    if hasattr(self, 'shipping_to_stock_cost_entry'):
                        current_val = self.shipping_to_stock_cost_entry.get()
                        if not current_val or utils.convert_to_float(current_val) == 0:
                            utils.set_entry_text(self.shipping_to_stock_cost_entry, f"{relocation_stock_val:.2f}")
                            if relocation_stock_val > 0 and hasattr(self, 'shipping_to_stock_type_var'):
                                self.shipping_to_stock_type_var.set("Aplus Logistic")

                    self._update_summary()
                else:
                    print(f"ℹ️ Not found transport info for {so_number}")

        except Exception as e:
            print(f"Error syncing transport cost: {e}")
        finally:
            if conn: self.app_container.release_connection(conn)

    def _update_summary(self, *args):
        product_subtotal = 0  
        supplier_payable_product_base = 0 
        overall_total_weight = 0
        
        for row_dict in self.product_rows:
            try:
                if not row_dict["name"].winfo_exists(): continue
                
                code = ""
                if hasattr(row_dict["code"], "get"):
                     code = row_dict["code"].get().strip().upper()

                qty = utils.convert_to_float(row_dict["qty"].get())
                price = utils.convert_to_float(row_dict["price"].get())
                weight = utils.convert_to_float(row_dict["weight"].get())
                discount_val = utils.convert_to_float(row_dict["discount_entry"].get())
                discount_type = row_dict["discount_type_var"].get()

                line_total = qty * price
                discount_amount = (line_total * (discount_val / 100.0)) if discount_type == "%" else discount_val
                row_final_price = line_total - discount_amount
                row_final_weight = qty * weight

                product_subtotal += row_final_price
                overall_total_weight += row_final_weight
                
                if code == '':
                    pass 
                else:
                    supplier_payable_product_base += row_final_price

                for entry, value in [(row_dict["total_price"], row_final_price), (row_dict["total_weight"], row_final_weight)]:
                    entry.configure(state="normal")
                    entry.delete(0, tk.END)
                    entry.insert(0, f"{value:,.2f}")
                    entry.configure(state="readonly")
            except (ValueError, tk.TclError):
                continue

        shipping_stock_cost = utils.convert_to_float(self.shipping_to_stock_cost_entry.get())
        shipping_site_cost = utils.convert_to_float(self.shipping_to_site_cost_entry.get())
        cutting_cost = utils.convert_to_float(self.cutting_cost_entry.get())
        end_of_bill_discount = utils.convert_to_float(self.end_of_bill_discount_entry.get())
        
        p1 = utils.convert_to_float(self.payment_entries["Payment 1"]["amount"].get())
        p2 = utils.convert_to_float(self.payment_entries["Payment 2"]["amount"].get())
        full_payment = utils.convert_to_float(self.payment_entries["Full Payment"]["amount"].get())
       
        supplier_payable_vatable = supplier_payable_product_base - end_of_bill_discount
        supplier_payable_non_vatable = 0.0
        separate_shipping_cost = 0.0
        
        shipping_stock_wht_amount = 0.0
        shipping_site_wht_amount = 0.0
        cutting_wht_amount = 0.0 

        if self.shipping_to_stock_type_var.get() == 'ซัพพลายเออร์จัดส่ง':
            stock_wht_type = self.shipping_to_stock_wht_var.get()
            if stock_wht_type == "1%": shipping_stock_wht_amount = shipping_stock_cost * 0.01
            elif stock_wht_type == "3%": shipping_stock_wht_amount = shipping_stock_cost * 0.03
            
            if self.shipping_to_stock_vat_var.get() == 'VAT': supplier_payable_vatable += shipping_stock_cost
            else: supplier_payable_non_vatable += shipping_stock_cost
        else:
            separate_shipping_cost += shipping_stock_cost

        if self.shipping_to_site_type_var.get() == 'ซัพพลายเออร์จัดส่ง':
            site_wht_type = self.shipping_to_site_wht_var.get()
            if site_wht_type == "1%": shipping_site_wht_amount = shipping_site_cost * 0.01
            elif site_wht_type == "3%": shipping_site_wht_amount = shipping_site_cost * 0.03

            if self.shipping_to_site_vat_var.get() == 'VAT': supplier_payable_vatable += shipping_site_cost
            else: supplier_payable_non_vatable += shipping_site_cost
        else:
            separate_shipping_cost += shipping_site_cost
            
        cutting_wht_type = self.cutting_wht_var.get()
        if cutting_wht_type == "1%": cutting_wht_amount = cutting_cost * 0.01
        elif cutting_wht_type == "3%": cutting_wht_amount = cutting_cost * 0.03
        
        if self.cutting_vat_var.get() == 'VAT': 
             pass
        else: 
             pass

        vat7_amount = supplier_payable_vatable * 0.07 if hasattr(self, 'vat_checkbox') and self.vat_checkbox.get() else 0.0
        product_wht3_amount = supplier_payable_vatable * 0.03 if hasattr(self, 'vat3_checkbox') and self.vat3_checkbox.get() else 0.0
        
        total_wht_deduction = product_wht3_amount + shipping_stock_wht_amount + shipping_site_wht_amount 
        
        grand_total_payable_to_supplier = (supplier_payable_vatable + vat7_amount - total_wht_deduction) + supplier_payable_non_vatable
        total_deposit = p1 + p2
        balance_due = grand_total_payable_to_supplier - total_deposit - full_payment

        def set_readonly_val(entry, value):
            if entry and entry.winfo_exists():
               entry.configure(state="normal"); entry.delete(0, "end")
               entry.insert(0, f"{value:,.2f}"); entry.configure(state="readonly")
   
        total_po_cost = (product_subtotal - end_of_bill_discount) + cutting_cost
        set_readonly_val(self.total_cost_entry, total_po_cost)

        set_readonly_val(self.total_weight_summary_entry, overall_total_weight)
        set_readonly_val(self.vat7_entry, vat7_amount)
        set_readonly_val(self.vat3_entry, product_wht3_amount)
        set_readonly_val(self.grand_total_with_vat_entry, supplier_payable_vatable + supplier_payable_non_vatable + vat7_amount)
        set_readonly_val(self.grand_total_payable_entry, grand_total_payable_to_supplier)
        set_readonly_val(self.separate_shipping_entry, separate_shipping_cost)
    
        self.total_deposit_var.set(f"{total_deposit:,.2f}")
       
        stock_vat_display = shipping_stock_cost * 0.07 if self.shipping_to_stock_vat_var.get() == 'VAT' else 0.0
        site_vat_display = shipping_site_cost * 0.07 if self.shipping_to_site_vat_var.get() == 'VAT' else 0.0
        cutting_vat_display = cutting_cost * 0.07 if self.cutting_vat_var.get() == 'VAT' else 0.0
        
        self.shipping_to_stock_vat_display_var.set(f"{stock_vat_display:,.2f}")
        self.shipping_to_site_vat_display_var.set(f"{site_vat_display:,.2f}")
        self.cutting_vat_display_var.set(f"{cutting_vat_display:,.2f}")
        
        self.shipping_to_stock_wht_display_var.set(f"{shipping_stock_wht_amount:,.2f}")
        self.shipping_to_site_wht_display_var.set(f"{shipping_site_wht_amount:,.2f}")
        self.cutting_wht_display_var.set(f"{cutting_wht_amount:,.2f}")
        
        cutting_total_val = cutting_cost + cutting_vat_display
        self.cutting_total_display_var.set(f"{cutting_total_val:,.2f}")

        if hasattr(self, 'balance_due_entry') and self.balance_due_entry.winfo_exists():
            if abs(balance_due) < 0.01: text, text_color, bg_color = "ยอดชำระครบถ้วน", "#15803D", "#BBF7D0"
            elif balance_due < 0: text, text_color, bg_color = f"ชำระเกิน {abs(balance_due):,.2f}", "#15803D", "#BBF7D0"
            else: text, text_color, bg_color = f"ยอดค้างชำระ {balance_due:,.2f}", "#B91C1C", "#FECACA"
            self.balance_due_var.set(text); self.balance_due_entry.configure(text_color=text_color, fg_color=bg_color)
        else:
            self.balance_due_var.set(f"{balance_due:,.2f}")

    def _so_create_string_vars(self):
        now = datetime.now()
        self.so_form_widgets['thai_months'] = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
        self.so_form_widgets['thai_month_map'] = {name: i+1 for i, name in enumerate(self.so_form_widgets['thai_months'])}
        
        self.so_form_widgets['customer_type_var'] = tk.StringVar(value="ลูกค้าเก่า")
        self.so_form_widgets['credit_term_var'] = tk.StringVar(value="เงินสด")
        self.so_form_widgets['commission_month_var'] = tk.StringVar(value=self.so_form_widgets['thai_months'][now.month - 1])
        self.so_form_widgets['commission_year_var'] = tk.StringVar(value=str(now.year + 543))
        self.so_form_widgets['payment1_percent_var'] = tk.StringVar(value="ระบุยอดเอง")
        self.so_form_widgets['payment2_percent_var'] = tk.StringVar(value="ระบุยอดเอง")
        self.so_form_widgets['sales_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['cutting_drilling_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['other_service_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['shipping_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['card_fee_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['payment_total_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['relocation_cost_vat_option_var'] = tk.StringVar(value="VAT")
        self.so_form_widgets['relocation_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['so_subtotal_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['so_vat_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['so_grand_total_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['so_vs_payment_result_var'] = tk.StringVar(value="-")
        self.so_form_widgets['difference_amount_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['cash_product_input_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['cash_service_total_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['cash_required_total_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['cash_actual_payment_var'] = tk.StringVar(value="0.00")
        self.so_form_widgets['cash_verification_result_var'] = tk.StringVar(value="-")

        self.so_form_widgets['sales_service_vat_option'] = tk.StringVar(value="VAT")
        self.so_form_widgets['cutting_drilling_fee_vat_option'] = tk.StringVar(value="VAT")
        self.so_form_widgets['other_service_fee_vat_option'] = tk.StringVar(value="VAT")
        self.so_form_widgets['shipping_vat_option_var'] = tk.StringVar(value="VAT")
        self.so_form_widgets['credit_card_fee_vat_option_var'] = tk.StringVar(value="VAT")

        self.rr_number_var = tk.StringVar(value="RR")
        self.payment1_method_var = tk.StringVar(value="ชำระสด")
        self.payment2_method_var = tk.StringVar(value="ชำระสด")
        self.delivery_type_var = tk.StringVar(value="ซัพพลายเออร์จัดส่ง")
        
        self.so_form_widgets['rr_number_var'] = self.rr_number_var
        self.so_form_widgets['payment1_method_var'] = self.payment1_method_var
        self.so_form_widgets['payment2_method_var'] = self.payment2_method_var
        self.so_form_widgets['delivery_type_var'] = self.delivery_type_var

    def _create_header(self):
        header_frame = CTkFrame(self, fg_color="transparent")
        header_frame.grid(row=0, column=0, sticky="ew", padx=20, pady=(10,5))
        CTkLabel(header_frame, text=f"ฝ่ายจัดซื้อ: {self.user_name} (ID: {self.user_key})", font=CTkFont(size=22, weight="bold"), text_color=self.theme["header"]).pack(side="left")

        button_container = CTkFrame(header_frame, fg_color="transparent")
        button_container.pack(side="right")
        
        self.tasks_button = CTkButton(button_container, text="My Tasks 🔔 (0)", command=self._open_my_tasks_window)
        self.tasks_button.pack(side="left", padx=(0, 5))

        CTkButton(button_container, 
                  text="🚚 จัดการค่าขนส่ง & ค่าตัด", 
                  command=self._open_transport_manager, 
                  fg_color="#8B5CF6", hover_color="#7C3AED" 
        ).pack(side="left", padx=5)

        CTkButton(button_container, text="🔍 ค้นหา SO", command=self._lookup_so_details, fg_color="#0891B2").pack(side="left", padx=5)

        CTkButton(button_container, text="📖 ดูประวัติ PO", command=lambda: self.app_container.show_history_window(), fg_color="#64748B").pack(side="left", padx=5)
        CTkButton(button_container, text="🔧 จัดการสินค้า", command=self._open_product_management_window, fg_color="#6D28D9", hover_color="#5B21B6").pack(side="left", padx=5)
        CTkButton(button_container, text="🏢 จัดการซัพพลายเออร์", command=self._switch_to_super_supplier_tab, fg_color="#F59E0B", hover_color="#D97706").pack(side="left", padx=5)

        CTkButton(button_container, text="Export PDF (PO อนุมัติ)", command=lambda: export_approved_pos_to_pdf(self, self.pg_engine), fg_color="#c026d3", hover_color="#a21caf").pack(side="left", padx=5)
        export_button = CTkButton(button_container, text="Export Excel (PO อนุมัติ)", command=lambda: export_approved_pos_to_excel(self, self.pg_engine), fg_color="#107C41", hover_color="#0B532B")
        export_button.pack(side="left", padx=5)
        self.toggle_so_data_button = CTkButton(button_container, text="ดูข้อมูล SO", command=self._open_so_popup, fg_color=self.sale_theme.get("primary", "#3B82F6"))
        self.toggle_so_data_button.pack(side="left", padx=5)
        CTkButton(button_container, text="ออกจากระบบ", command=self.app_container.show_login_screen, fg_color="transparent", border_color="#D32F2F", text_color="#D32F2F", border_width=2, hover_color="#FFEBEE").pack(side="right", padx=(5, 0))
    
    def _switch_to_super_supplier_tab(self):
        """สลับหน้าจอไปยัง Tab 'Super Supplier List'"""
        try:
            # ใช้ชื่อ Tab ให้ตรงกับที่คุณอู๋ตั้งไว้ตอน .add("Super Supplier List")
            self.tab_view.set("Super Supplier List") 
        except ValueError:
            from tkinter import messagebox
            messagebox.showerror("ไม่พบหน้าต่าง", "ไม่สามารถเปิดหน้า Super Supplier List ได้")

    def _on_tab_changed(self):
        """เมื่อสลับ Tab ให้โหลดข้อมูล Supplier ใหม่ เพื่ออัปเดต Data ที่เพิ่มมาจากหน้าอื่น"""
        current_tab = self.tab_view.get()
        if current_tab == "สร้างใบสั่งซื้อ (PO)":
            self._load_supplier_data()

    def _open_so_selection_dialog(self):
        self.app_container.open_so_print_dialog()

    def _on_destroy(self, event):
        if hasattr(event, 'widget') and event.widget is self:
            
            self.is_running = False 
            
            self._stop_polling()
            
            if self.sales_data_popup and self.sales_data_popup.winfo_exists():
                self.sales_data_popup._on_popup_close() 
                self.sales_data_popup.destroy()
                self.sales_data_popup = None
                
            if self.tasks_window and self.tasks_window.winfo_exists():
                self.tasks_window.destroy()
                self.tasks_window = None
                
            if self.product_management_window and self.product_management_window.winfo_exists():
                self.product_management_window.destroy()
                self.product_management_window = None

    def _stop_polling(self):
        if self.polling_job_id: self.after_cancel(self.polling_job_id); self.polling_job_id = None
            
    def _poll_and_update_tasks_badge(self):
        if not self.is_running:
            return

        try:
            if not self.winfo_exists():
                return
        except Exception:
            return

        self._update_tasks_badge()
        
        if self.is_running:
            try:
                self.polling_job_id = self.after(30000, self._poll_and_update_tasks_badge)
            except Exception:
                pass

    def _update_tasks_badge(self):
        if not self.is_running: return
        
        conn = None
        try:
            conn = self.app_container.get_connection()
            with conn.cursor() as cursor:
                cursor.execute("SELECT COUNT(*) FROM notifications WHERE user_key_to_notify = %s AND is_read = FALSE AND message LIKE 'SO ใหม่รอสร้าง PO%%'", (self.user_key,)); new_so_count = cursor.fetchone()[0]
                cursor.execute("SELECT COUNT(*) FROM purchase_orders WHERE user_key = %s AND status = 'Rejected'", (self.user_key,)); rejected_count = cursor.fetchone()[0]
                cursor.execute("SELECT COUNT(*) FROM purchase_orders WHERE user_key = %s AND status = 'Draft'", (self.user_key,)); draft_count = cursor.fetchone()[0]
            
            total_tasks = new_so_count + rejected_count + draft_count
            
            if self.is_running and hasattr(self, 'tasks_button'):
                try:
                    self.tasks_button.configure(text=f"My Tasks 🔔 ({total_tasks})")
                    if total_tasks > 0: self.tasks_button.configure(fg_color="#F59E0B", hover_color="#D97706")
                    else: self.tasks_button.configure(fg_color=("#3B8ED0", "#1F6AA5"), hover_color=("#36719F", "#144870"))
                except Exception:
                    pass 

        except Exception as e:
            if "application has been destroyed" not in str(e):
                print(f"Error updating tasks badge: {e}")
        finally:
            if conn: self.app_container.release_connection(conn)

    def _open_my_tasks_window(self):
        try:
            if self.tasks_window and self.tasks_window.winfo_exists():
                self.tasks_window.lift()
                self.tasks_window.focus()
                return
        except (tk.TclError, AttributeError):
            self.tasks_window = None

        self.tasks_window = MyTasksWindow(self, purchasing_screen_instance=self)

    def _open_product_management_window(self):
        if self.product_management_window is None or not self.product_management_window.winfo_exists():
            self.product_management_window = ProductManagementWindow(self, purchasing_screen_instance=self)
        else:
            self.product_management_window.focus()

    def select_so_from_task(self, so_number):
        if self.so_entry.winfo_exists():
            self.so_entry.set(so_number)
        
        self._on_so_selected(so_number)
        
        self._update_tasks_badge()
    
    def _open_so_popup(self):
        if self.current_commission_data is None:
            messagebox.showinfo("ข้อมูล SO", "กรุณาเลือก SO Number ก่อน", parent=self)
            return
        if self.sales_data_popup and self.sales_data_popup.winfo_exists():
            self.sales_data_popup.focus()
            return
        
        # [ต้องแน่ใจว่าได้อิมพอร์ต SOPopupWindow ไว้ด้านบนแล้ว]
        from history_windows import SOPopupWindow 
        self.sales_data_popup = SOPopupWindow(
            master=self,
            app_container=self.app_container,
            sales_data=self.current_commission_data,
            so_shared_vars=self.so_form_widgets,
            sale_theme=self.sale_theme,
            on_save_callback=lambda: self._on_so_selected(self.so_entry.get(), is_editing=True)
        )
    
    def _save_so_changes_from_popup(self, so_id, so_shared_vars_data, current_popup_widgets_ref):
        updated_data = {}
        
        key_map = {
            'customer_name_entry': 'customer_name', 'customer_id_entry': 'customer_id',
            'credit_term_entry': 'credit_term', 'pickup_location_entry': 'pickup_location',
            'pickup_rego_entry': 'pickup_registration', 'bill_date_selector': 'bill_date', 
            'delivery_date_selector': 'delivery_date', 'payment_date_selector': 'payment_date', 
            'date_to_wh_selector': 'date_to_warehouse', 'date_to_customer_selector': 'date_to_customer',
            'sales_amount_entry': 'sales_service_amount', 'cutting_drilling_fee_entry': 'cutting_drilling_fee',
            'other_service_fee_entry': 'other_service_fee', 'shipping_cost_entry': 'shipping_cost',
            'relocation_cost_entry': 'relocation_cost', 'credit_card_fee_entry': 'credit_card_fee',
            'transfer_fee_entry': 'transfer_fee', 'wht_fee_entry': 'wht_3_percent',
            'brokerage_fee_entry': 'brokerage_fee', 'coupon_value_entry': 'coupons',
            'giveaway_value_entry': 'giveaways', 'cash_product_input_entry': 'cash_product_input',
            'cash_actual_payment_entry': 'cash_actual_payment'
        }

        numeric_keywords = ['amount', 'cost', 'fee', 'wht', 'price', 'percent', 'coupons', 'giveaways']

        for widget_key, data_key in key_map.items():
            value = None
            if widget_key in current_popup_widgets_ref:
                widget = current_popup_widgets_ref[widget_key]
                if widget and widget.winfo_exists():
                    if isinstance(widget, DateSelector):
                        value = widget.get_date()
                    elif isinstance(widget, (NumericEntry, CTkEntry)):
                        value = widget.get()
                        if any(keyword in data_key for keyword in numeric_keywords):
                            value = utils.convert_to_float(value)
            
            if value is not None:
                updated_data[data_key] = value

        shared_vars_map = {
            'delivery_type_var': 'delivery_type',
            'sales_service_vat_option': 'sales_service_vat_option',
            'cutting_drilling_fee_vat_option': 'cutting_drilling_fee_vat_option',
            'other_service_fee_vat_option': 'other_service_fee_vat_option',
            'shipping_vat_option_var': 'shipping_vat_option',
            'credit_card_fee_vat_option_var': 'credit_card_fee_vat_option',
        }
        for var_key, data_key in shared_vars_map.items():
             if var_key in so_shared_vars_data:
                updated_data[data_key] = so_shared_vars_data[var_key].get()

        def _safe_get_float(entry_widget):
            if entry_widget and hasattr(entry_widget, 'winfo_exists') and entry_widget.winfo_exists():
                try: return utils.convert_to_float(entry_widget.get())
                except (ValueError, tk.TclError): return 0.0
            return 0.0

        p1 = _safe_get_float(current_popup_widgets_ref.get('payment1_amount_entry'))
        p2 = _safe_get_float(current_popup_widgets_ref.get('payment2_amount_entry'))
        updated_data['total_payment_amount'] = p1 + p2

        updated_data['so_grand_total'] = utils.convert_to_float(so_shared_vars_data['so_grand_total_var'].get())
        updated_data['difference_amount'] = utils.convert_to_float(so_shared_vars_data['difference_amount_var'].get())

        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("SELECT column_name FROM information_schema.columns WHERE table_name = 'commissions'")
                db_columns = {row[0] for row in cursor.fetchall()}
            
            final_data_to_save = {k: v for k, v in updated_data.items() if k in db_columns}
            set_clauses = [f'"{k}" = %s' for k, v in final_data_to_save.items()]
            params = list(final_data_to_save.values()) + [so_id]
            sql_update = f"UPDATE commissions SET {', '.join(set_clauses)} WHERE id = %s"
            
            with conn.cursor() as cursor: 
                cursor.execute(sql_update, tuple(params))
            conn.commit()
            
            messagebox.showinfo("สำเร็จ", f"บันทึกข้อมูล SO Number: {self.current_commission_data.get('so_number')} เรียบร้อยแล้ว", parent=self)
            
            reloaded_df = pd.read_sql_query("SELECT * FROM commissions WHERE id = %s", self.app_container.pg_engine, params=(so_id,))
            if not reloaded_df.empty: 
                self.current_commission_data = reloaded_df.iloc[0].to_dict()
            else: 
                self.current_commission_data = None
            
        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการบันทึกข้อมูล SO จาก Pop-up:\n{e}\n{traceback.format_exc()}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def _on_so_selected(self, selection_string: str, is_editing: bool = False):
        so_number = ""
        if selection_string and '|' in selection_string:
            so_number = selection_string.split('|')[0].strip()
        else:
            so_number = selection_string.strip()

        if not so_number:
            self.handle_clear_button_press(confirm=False)
            return
        conn = self.app_container.get_connection()
        self.sync_transport_cost_to_po(so_number)
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                cursor.execute("SELECT id, status, user_key FROM commissions WHERE so_number = %s AND is_active = 1 LIMIT 1", (so_number,))
                so_id_in_commissions, so_status, so_user_key = cursor.fetchone() if cursor.rowcount > 0 else (None, None, None)

                if not is_editing:
                    if so_id_in_commissions is None:
                        messagebox.showwarning("ไม่พบ SO", f"ไม่พบ SO Number: {so_number} ในสถานะที่พร้อมดำเนินการ", parent=self); self.so_entry.set(""); return
                    if so_status == 'Pending PU':
                        cursor.execute("UPDATE commissions SET status = 'PO In Progress', user_key = %s, claim_timestamp = %s WHERE id = %s", (self.user_key, datetime.now(), so_id_in_commissions)); conn.commit()
                        messagebox.showinfo("Claim SO", f"คุณได้ Claim SO: {so_number} เพื่อดำเนินการสร้าง PO แล้ว", parent=self)
                    elif so_status == 'PO In Progress' and so_user_key == self.user_key:
                        pass
                    elif so_status == 'PO In Progress' and so_user_key != self.user_key:
                        messagebox.showwarning("SO ถูกเลือกไปแล้ว", f"SO: {so_number} ถูกผู้ใช้งานอื่น (User ID: {so_user_key}) เลือกไปแล้ว", parent=self)
                        self.so_entry.configure(values=self._get_commission_so_numbers()); self.so_entry.set(""); return
                    else:
                        messagebox.showwarning("SO ไม่พร้อม", f"SO: {so_number} อยู่ในสถานะ '{so_status}' ไม่สามารถสร้าง PO ได้", parent=self)
                        self.so_entry.configure(values=self._get_commission_so_numbers()); self.so_entry.set(""); return
                
            df = pd.read_sql_query("SELECT * FROM commissions WHERE so_number = %s AND is_active = 1 LIMIT 1", self.pg_engine, params=(so_number,))
            if not df.empty:
                self.current_commission_data = df.iloc[0].to_dict(); self._open_so_popup()
            else:
                self.current_commission_data = None; messagebox.showerror("ไม่พบข้อมูล SO", f"ไม่พบข้อมูลสำหรับ SO Number: {so_number}", parent=self)
                self.so_entry.set("")
                if self.sales_data_popup and self.sales_data_popup.winfo_exists(): self.sales_data_popup.destroy(); self.sales_data_popup = None
        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดระหว่างการเลือก SO: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def handle_clear_button_press(self, confirm=True):
        if confirm and not messagebox.askyesno("ยืนยัน", "คุณต้องการล้างข้อมูลทั้งหมดในฟอร์มใช่หรือไม่?", parent=self): return
        if self.current_commission_data:
            so_id_to_release = self.current_commission_data.get('id')
            so_number_to_release = self.current_commission_data.get('so_number')
            conn = self.app_container.get_connection()
            try:
                with conn.cursor() as cursor:
                    cursor.execute("SELECT COUNT(*) FROM purchase_orders WHERE so_number = %s", (so_number_to_release,))
                    po_count = cursor.fetchone()[0]
                    
                    if po_count == 0:
                        cursor.execute("UPDATE commissions SET status = 'Pending PU', user_key = NULL, claim_timestamp = NULL WHERE id = %s AND status = 'PO In Progress' AND user_key = %s", (so_id_to_release, self.user_key))
                        conn.commit()
                        
                    self.so_entry.configure(values=self._get_commission_so_numbers())
            except Exception as e:
                if conn: conn.rollback(); print(f"Error releasing SO status: {e}")
            finally:
                if conn: self.app_container.release_connection(conn)
        
        self._clear_form(confirm=False)

    def _create_po_form_layout(self, parent):
        self.purchasing_form_frame = CTkScrollableFrame(parent, corner_radius=10, fg_color="#D6D7D8", label_text="ฟอร์มใบสั่งซื้อ (PO)")
        self.purchasing_form_frame.pack(fill="both", expand=True)
        self.purchasing_form_frame.grid_columnconfigure(0, weight=1)
        self._create_top_info_frame(self.purchasing_form_frame)
        self._create_product_grid(self.purchasing_form_frame)
        self._create_bottom_summary_frame(self.purchasing_form_frame)
        self._create_footer_frame(self.purchasing_form_frame)
    
    def _create_top_info_frame(self, parent):
        top_frame = CTkFrame(parent, fg_color="#F9FAFB")
        top_frame.pack(fill="x", padx=10, pady=10)
        
        top_frame.grid_columnconfigure(1, weight=1)
        top_frame.grid_columnconfigure(3, weight=1)
        top_frame.grid_columnconfigure(5, weight=1)
        top_frame.grid_columnconfigure(7, weight=1)

        CTkLabel(top_frame, text="SO Number:").grid(row=0, column=0, sticky="w", padx=10, pady=5)

        so_selection_frame = CTkFrame(top_frame, fg_color="transparent")
        so_selection_frame.grid(row=0, column=1, columnspan=7, sticky="ew", padx=10, pady=5)
        so_selection_frame.grid_columnconfigure(0, weight=1)

        self.so_entry = CTkComboBox(
            so_selection_frame,
            values=self._get_commission_so_numbers_formatted(),
            command=self._on_so_selected
        )
        self.so_entry.set("")
        self.so_entry.grid(row=0, column=0, sticky="ew")

        action_buttons_frame = CTkFrame(so_selection_frame, fg_color="transparent")
        action_buttons_frame.grid(row=0, column=1, sticky="e", padx=(10, 0))

        edit_so_button = CTkButton(action_buttons_frame, text="แก้ไข SO", width=100, command=self._edit_so_number, fg_color="#EAB308", hover_color="#CA8A04")
        edit_so_button.pack(side="left", padx=5)

        cancel_so_button = CTkButton(action_buttons_frame, text="ยกเลิก SO", width=100, command=self._cancel_so_record, fg_color="#DC2626", hover_color="#B91C1C")
        cancel_so_button.pack(side="left", padx=5)

        refresh_button = CTkButton(action_buttons_frame, text="🔄", width=35, command=self._refresh_so_list)
        refresh_button.pack(side="left", padx=5)

        CTkLabel(top_frame, text="เอกสาร PO/ST:").grid(row=1, column=0, sticky="w", padx=10, pady=5)
        po_st_frame = CTkFrame(top_frame, fg_color="transparent")
        po_st_frame.grid(row=1, column=1, sticky="ew", padx=10, pady=5)
        po_st_frame.grid_columnconfigure(1, weight=1)
        self.po_number_type_var = tk.StringVar(value="PO"); self.po_number_type_var.trace_add("write", self._on_po_number_type_changed)
        self.po_type_dropdown = CTkOptionMenu(po_st_frame, variable=self.po_number_type_var, values=list(self.PO_PREFIXES), width=80, **self.dropdown_style)
        self.po_type_dropdown.grid(row=0, column=0, sticky="w", padx=(0,5))
        self.po_number_input_var = tk.StringVar(); self.po_number_input_var.trace_add("write", self._validate_po_input)
        self.po_number_entry = CTkEntry(po_st_frame, font=self.entry_font, textvariable=self.po_number_input_var)
        self.po_number_entry.grid(row=0, column=1, sticky="ew")
        self.po_number_entry.bind("<FocusIn>", self._on_po_focus_in)
        self.po_number_entry.bind("<FocusOut>", self._check_px_on_po_entry)
        self.po_number_entry.bind("<Return>", self._check_px_on_po_entry)
        # Warning label แสดงเมื่อ core ของ PO ไม่ตรงกับ SO
        self.po_core_warning_label = CTkLabel(po_st_frame, text="", font=CTkFont(size=11), text_color="#DC2626", anchor="w")
        self.po_core_warning_label.grid(row=1, column=0, columnspan=2, sticky="ew", padx=2, pady=(0, 2))
        CTkLabel(top_frame, text="RR Number:").grid(row=1, column=2, sticky="w", padx=10, pady=5)
        self.rr_number_var.trace_add("write", self._force_uppercase_rr)
        self.rr_number_entry = CTkEntry(top_frame, font=self.entry_font, textvariable=self.rr_number_var)
        self.rr_number_entry.grid(row=1, column=3, sticky="ew", padx=10, pady=5)
        CTkLabel(top_frame, text="แผนก:").grid(row=1, column=4, sticky="w", padx=(20, 10), pady=5)
        self.department_entry = CTkEntry(top_frame, font=self.entry_font); self.department_entry.grid(row=1, column=5, sticky="ew", padx=10, pady=5)
        CTkLabel(top_frame, text="PUR Order :").grid(row=1, column=6, sticky="w", padx=(20, 10), pady=5)
        self.pur_order_entry = CTkEntry(top_frame, font=self.entry_font); self.pur_order_entry.grid(row=1, column=7, sticky="ew", padx=10, pady=5)
        sup_frame = CTkFrame(top_frame, fg_color="transparent"); sup_frame.grid(row=2, column=0, columnspan=8, sticky="ew", padx=5, pady=5)
        sup_frame.grid_columnconfigure(1, weight=4); sup_frame.grid_columnconfigure(3, weight=2); sup_frame.grid_columnconfigure(5, weight=2); sup_frame.grid_columnconfigure(6, weight=1); sup_frame.grid_columnconfigure(7, weight=1)
        CTkLabel(sup_frame, text="Supplier Name:").grid(row=0, column=0, sticky="w", padx=5, pady=3)
        sup_name_frame = CTkFrame(sup_frame, fg_color="transparent")
        sup_name_frame.grid(row=0, column=1, sticky="ew", padx=(0,10), pady=3)
        sup_name_frame.grid_columnconfigure(0, weight=1)
        self.supplier_name_combo = AutoCompleteEntry(
            master=sup_name_frame, completion_list=self.supplier_completion_data,
            display_key='name', command=self._on_supplier_selected,
            placeholder_text="พิมพ์เพื่อค้นหาซัพพลายเออร์...")
            
        # 🟢 1. เติมคำสั่ง grid กลับมา (เพื่อให้ช่องกรอกแสดงผลเต็มกรอบ)
        self.supplier_name_combo.grid(row=0, column=0, sticky="ew")
        
        # 🟢 2. เติม Label "Supplier Code:" กลับมาใน column=2
        CTkLabel(sup_frame, text="Supplier Code:").grid(row=0, column=2, sticky="w", padx=5, pady=3)

        self.supplier_code_entry = CTkEntry(sup_frame, font=self.entry_font)
        self.supplier_code_entry.grid(row=0, column=3, sticky="ew", padx=(0,10), pady=3)
        CTkLabel(sup_frame, text="Credit Term:").grid(row=0, column=4, sticky="w", padx=5, pady=3)
        self.credit_term_entry = CTkEntry(sup_frame, font=self.entry_font); self.credit_term_entry.grid(row=0, column=5, sticky="ew", padx=(0,10), pady=3)
        self.update_supplier_button = CTkButton(sup_frame, text="บันทึก/อัปเดต", width=120, command=self._save_or_update_supplier)
        self.update_supplier_button.grid(row=0, column=6, sticky="e", padx=(5, 10), pady=3)
        mode_frame = CTkFrame(sup_frame, fg_color="transparent"); mode_frame.grid(row=0, column=7, sticky="e", padx=(10, 5), pady=3)
        CTkRadioButton(mode_frame, text="Single PO/ST", variable=self.po_mode_var, value="Single-PO").pack(side="left")
        CTkRadioButton(mode_frame, text="Multiple PO/ST", variable=self.po_mode_var, value="Multiple-PO").pack(side="left", padx=10)
        
    def _on_po_number_type_changed(self, *args):
        self._validate_po_input()
        self._sync_item_status_with_po_type()

    def _sync_item_status_with_po_type(self):
        """เลือกเอกสาร MT → ทุกรายการเป็น MT ให้ (ยังเปลี่ยนรายบรรทัดได้) ; เปลี่ยนออกจาก MT → รายการ MT กลับเป็น Stock"""
        selected, previous = self.po_number_type_var.get(), getattr(self, "_previous_po_type", "PO")
        self._previous_po_type = selected
        for row in self.product_rows:
            if selected == "MT" and previous != "MT":
                row["status_var"].set("MT")
            elif selected != "MT" and previous == "MT" and row["status_var"].get() == "MT":
                row["status_var"].set("Stock")

    @staticmethod
    def _extract_po_core(number: str) -> str:
        """ตัด prefix 2 ตัวแรก (SO/PO/ST/RR) และ suffix ตัวอักษรท้าย (A/B/C)
        ตัวอย่าง: SO6905ID001 → 6905ID001, PO6905ID001A → 6905ID001"""
        s = number.strip().upper()
        s = re.sub(r'^[A-Z]{2}', '', s)       # ตัด prefix 2 ตัว
        s = re.sub(r'[A-Z]+$', '', s)          # ตัด trailing letters (suffix)
        return s

    def _validate_po_input(self, *args):
        current_text = self.po_number_input_var.get(); selected_type = self.po_number_type_var.get(); new_text = current_text.upper()
        if not new_text: new_text = selected_type
        elif new_text.startswith(selected_type): pass
        elif new_text[:2] in self.PO_PREFIXES: new_text = selected_type + new_text[2:]      # พิมพ์/วางเลขที่ขึ้นต้นด้วยชนิดอื่น → สลับเป็นชนิดที่เลือก
        else: new_text = selected_type + new_text
        if new_text != current_text: self.po_number_input_var.set(new_text); self.after(10, lambda: self.po_number_entry.icursor(tk.END))


    def _force_uppercase_rr(self, *args):
        current_text = self.rr_number_var.get(); new_text = current_text.upper()
        if not new_text.startswith("RR"): new_text = "RR" if new_text == "" else "RR" + new_text
        if new_text != current_text: self.rr_number_var.set(new_text); self.after(10, lambda: self.rr_number_entry.icursor(tk.END))

    def _on_po_focus_in(self, event):
        current_text = self.po_number_input_var.get(); selected_type = self.po_number_type_var.get()
        if not current_text.startswith(selected_type): self.po_number_input_var.set(selected_type + current_text)
        self.po_number_entry.icursor(tk.END)
    
    def _check_px_on_po_entry(self, event=None):
        try:
            po_num = self.po_number_input_var.get().strip().upper()
            current_so_string = self.so_entry.get()
            so_number = ""
            if "|" in current_so_string:
                so_number = current_so_string.split("|")[0].strip()
            else:
                so_number = current_so_string.strip()

            print(f"DEBUG: Triggering sync for PO: '{po_num}'")

            if so_number:
                self.sync_transport_cost_to_po(so_number)

            if po_num:
                self._sync_from_transport_orders(po_num)

            # --- ตรวจสอบ core ของ PO กับ SO (เฉพาะตอน FocusOut/Enter) ---
            warning_label = getattr(self, 'po_core_warning_label', None)
            if warning_label and so_number and po_num and len(po_num) > 2:
                so_core = self._extract_po_core(so_number)
                po_core = self._extract_po_core(po_num)
                if so_core and po_core and so_core != po_core:
                    warning_label.configure(
                        text=f"⚠ เลข PO ไม่ตรงกับ SO  (SO core: {so_core}  |  PO core: {po_core})",
                        text_color="#DC2626"
                    )
                else:
                    warning_label.configure(text="")
            elif warning_label:
                warning_label.configure(text="")

        except Exception as e:
            print(f"Error in _check_px_on_po_entry: {e}")
            traceback.print_exc()
            
    def _sync_from_transport_orders(self, po_number):
        conn = self.app_container.get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                cursor.execute("""
                    SELECT transport_type, transport_cost, transporter_name, license_plate, 
                           vat_amount, wht_percent, remarks
                    FROM transport_orders 
                    WHERE ref_po_number = %s
                """, (po_number,))
                
                rows = cursor.fetchall()
                
                if not rows:
                    return 

                print(f"found {len(rows)} transport records for {po_number}")
                
                for row in rows:
                    t_type = row['transport_type'] 
                    driver = row['transporter_name'] or ""
                    plate = row['license_plate'] or ""
                    cost = row['transport_cost'] or 0.0
                    vat_amt = row['vat_amount'] or 0.0
                    wht_pct = row['wht_percent'] or 0.0
                    remark = row['remarks'] or ""
                    
                    vat_option = "VAT" if vat_amt > 0 else "CASH"

                    wht_option = "ไม่มีหัก"
                    if wht_pct == 1.0: wht_option = "1%"
                    elif wht_pct == 3.0: wht_option = "3%"

                    if t_type == 'Stock':
                        utils.set_entry_text(self.shipping_to_stock_cost_entry, f"{cost:.2f}")
                        utils.set_entry_text(self.shipping_to_stock_driver_entry, driver)
                        utils.set_entry_text(self.shipping_to_stock_plate_entry, plate)
                        utils.set_entry_text(self.shipping_to_stock_notes_entry, remark)

                        self.shipping_to_stock_vat_var.set(vat_option)
                        self.shipping_to_stock_wht_var.set(wht_option)
                        self.shipping_to_stock_type_var.set("Aplus Logistic")

                    elif t_type == 'Site':
                        utils.set_entry_text(self.shipping_to_site_cost_entry, f"{cost:.2f}")
                        utils.set_entry_text(self.shipping_to_site_driver_entry, driver)
                        utils.set_entry_text(self.shipping_to_site_plate_entry, plate)
                        utils.set_entry_text(self.shipping_to_site_notes_entry, remark)

                        self.shipping_to_site_vat_var.set(vat_option)
                        self.shipping_to_site_wht_var.set(wht_option)
                        self.shipping_to_site_type_var.set("Aplus Logistic")

                self._update_summary()
                messagebox.showinfo("Sync ข้อมูล", f"ดึงข้อมูลค่ารถจริงจาก Admin (พร้อม VAT/WHT/หมายเหตุ) สำหรับ {po_number} เรียบร้อยแล้ว", parent=self)

        except Exception as e:
            print(f"Error syncing from transport orders: {e}")
        finally:
            if conn: self.app_container.release_connection(conn)

    def _on_supplier_selected(self, selection_dict):
        if not selection_dict:
            return

        self.editing_supplier_id = None
        
        self.supplier_name_combo.delete(0, tk.END)
        self.supplier_code_entry.delete(0, tk.END)
        self.credit_term_entry.delete(0, tk.END)

        self.editing_supplier_id = selection_dict.get('id')
        self.supplier_name_combo.insert(0, selection_dict.get('name', ''))
        self.supplier_code_entry.insert(0, selection_dict.get('code', ''))
        
        credit_term_map = {'เงินสด': 'เงินสด', '0': 'เงินสด', '7': 'Cr 7', '15': 'Cr 15', '30': 'Cr 30'}
        term_value = str(selection_dict.get('term', 'เงินสด')).strip()
        self.credit_term_entry.insert(0, credit_term_map.get(term_value, term_value))

        default_acc_type = selection_dict.get('bank_account_type', 'ออมทรัพย์')
        for p_type, widgets in self.payment_entries.items():
            if 'acc_type_var' in widgets:
                if not default_acc_type: 
                    default_acc_type = 'ออมทรัพย์'
                widgets['acc_type_var'].set(default_acc_type)

    def _save_or_update_supplier(self):
        name, code, term = self.supplier_name_combo.get().strip(), self.supplier_code_entry.get().strip(), self.credit_term_entry.get().strip()
        if not name or not code: messagebox.showwarning("ข้อมูลไม่ครบ", "กรุณากรอกชื่อและรหัสซัพพลายเออร์", parent=self); return
        conn = self.app_container.get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                cursor.execute("SELECT id FROM suppliers WHERE supplier_code = %s", (code,)); existing_by_code = cursor.fetchone()
                is_update = False
                
                for k, v in self.supplier_data_map.items():
                    if v['name'] == name:
                        self.editing_supplier_id = v['id']
                        is_update = True
                        break
                
                if is_update:
                    if existing_by_code and existing_by_code['id'] != self.editing_supplier_id: messagebox.showerror("ข้อมูลซ้ำ", "รหัสซัพพลายเออร์นี้ถูกใช้แล้ว", parent=self); return
                    cursor.execute("UPDATE suppliers SET supplier_name = %s, supplier_code = %s, credit_term = %s WHERE id = %s", (name, code, term, self.editing_supplier_id)); messagebox.showinfo("สำเร็จ", f"อัปเดตข้อมูล '{name}' เรียบร้อยแล้ว", parent=self)
                else:
                    if existing_by_code: messagebox.showerror("ข้อมูลซ้ำ", "รหัสซัพพลายเออร์นี้มีอยู่แล้ว", parent=self); return
                    cursor.execute("INSERT INTO suppliers (supplier_name, supplier_code, credit_term) VALUES (%s, %s, %s)", (name, code, term)); messagebox.showinfo("สำเร็จ", f"เพิ่มซัพพลายเออร์ใหม่ '{name}' เรียบร้อยแล้ว", parent=self)
            conn.commit()
        except Exception as e:
            if conn: conn.rollback(); messagebox.showerror("Database Error", f"เกิดข้อผิดพลาด: {e}", parent=self)
        finally: self.app_container.release_connection(conn); self._load_supplier_data()
    
    def _on_product_selected(self, selection_dict, row_widgets):
        if not selection_dict: return

        code_entry_widget = row_widgets.get("code")
        if code_entry_widget:
            code_entry_widget.delete(0, tk.END)
            code_entry_widget.insert(0, selection_dict.get('code', ''))
        
        code = selection_dict.get('code')
        product_data = self.product_data_map.get(code)
        
        if product_data:
            row_widgets['master_data'] = {
                "product_name": product_data.get("name", ""),
                "warehouse": product_data.get("warehouse", "")
            }
            
            row_widgets["name_var"].set(str(product_data.get("name") or ""))
            row_widgets["warehouse_var"].set(str(product_data.get("warehouse") or ""))
            
            last_price = product_data.get("last_price")
            last_weight = product_data.get("last_weight")

            price_entry = row_widgets.get("price")
            if price_entry and price_entry.winfo_exists():
                price_entry.delete(0, "end")
                if pd.notna(last_price):
                    price_entry.insert(0, f"{last_price:.3f}")

            weight_entry = row_widgets.get("weight")
            if weight_entry and weight_entry.winfo_exists():
                weight_entry.delete(0, "end")
                if pd.notna(last_weight):
                    weight_entry.insert(0, f"{last_weight:.2f}")
            
            self._update_summary()
            self._check_for_override(row_widgets)

    def _check_for_override(self, row_dict):
        master_data = row_dict.get('master_data')
        if not master_data:
            return

        current_name = row_dict["name_var"].get()
        original_name = master_data.get("product_name", "")
        is_name_changed = current_name != original_name

        current_warehouse = row_dict["warehouse_var"].get()
        original_warehouse = master_data.get("warehouse", "")
        is_warehouse_changed = current_warehouse != original_warehouse

        if is_name_changed or is_warehouse_changed:
            row_dict["warning_label"].configure(text="*แก้ไข", text_color="orange")
        else:
            row_dict["warning_label"].configure(text="")
    
    def _get_commission_so_numbers(self):
        try:
            query = "SELECT DISTINCT so_number FROM commissions WHERE (status = 'Pending PU' OR (status = 'PO In Progress' AND user_key = %s)) AND is_active = 1 ORDER BY so_number;"
            df = pd.read_sql_query(query, self.pg_engine, params=(self.user_key,)); return [""] + df['so_number'].tolist()
        except Exception as e: print(f"Error fetching available SO numbers: {e}"); messagebox.showerror("Database Error", f"ไม่สามารถดึงข้อมูล SO ได้: {e}", parent=self); return [""]
    
    def _load_supplier_data(self):
        try:
            df = pd.read_sql("""
                SELECT id, supplier_name, supplier_code, credit_term, bank_account_type 
                FROM suppliers 
                ORDER BY supplier_name
            """, self.pg_engine)
            
            self.supplier_completion_data = []
            self.supplier_data_map = {} 
            
            for _, row in df.iterrows():
                name = str(row['supplier_name'] or '').strip()
                code = str(row['supplier_code'] or '').strip()
                
                if not name:
                    continue

                if code:
                    display_text = f"{name} ({code})" 
                else:
                    display_text = name

                item_data = {
                    "id": row['id'],
                    "name": name,
                    "code": code,
                    "term": row.get('credit_term', 'เงินสด'),
                    "bank_account_type": row.get('bank_account_type', 'ออมทรัพย์'), 
                    "display": display_text 
                }

                self.supplier_completion_data.append(item_data)
                self.supplier_data_map[name] = item_data

            if hasattr(self, 'supplier_name_combo') and self.supplier_name_combo.winfo_exists():
                self.supplier_name_combo.display_key = 'display'  
                self.supplier_name_combo.update_completion_list(self.supplier_completion_data)

            print(f"✅ โหลดข้อมูลซัพพลายเออร์สำเร็จ {len(self.supplier_completion_data)} รายการ")

        except Exception as e: 
            print(f"❌ ERROR: เกิดข้อผิดพลาดในการโหลดข้อมูลซัพพลายเออร์: {e}")
            self.supplier_completion_data = []
            self.supplier_data_map = {}
    
    def _load_product_master_data(self):
        try:
            query = "SELECT product_code, product_name, warehouse, last_unit_price, last_weight_per_unit FROM products ORDER BY product_code"
            df = pd.read_sql(query, self.pg_engine)
            
            self.product_completion_data = []
            MAX_NAME_LENGTH = 50
            for _, row in df.iterrows():
                name = row['product_name'] or ""
                display_name = name[:MAX_NAME_LENGTH] + '...' if len(name) > MAX_NAME_LENGTH else name
                display_text = f"{row['product_code']} - {display_name}"

                self.product_completion_data.append({
                    "name": name,
                    "code": row['product_code'],
                    "warehouse": row.get('warehouse', ''),
                    "display": display_text,
                    "last_price": row.get('last_unit_price'),
                    "last_weight": row.get('last_weight_per_unit')
                })

            self.product_data_map = {item['code']: item for item in self.product_completion_data}

            for row_dict in self.product_rows:
                if "code" in row_dict and isinstance(row_dict["code"], AutoCompleteEntry) and row_dict["code"].winfo_exists():
                    row_dict["code"].update_completion_list(self.product_completion_data)

        except Exception as e: 
            print(f"Error loading product master data: {e}")
            self.product_completion_data = []
            self.product_data_map = {}

    def _create_product_grid(self, parent):
        product_container = CTkFrame(parent, fg_color="#D6D7D8")
        product_container.pack(fill="x", expand=True, padx=10, pady=5)
        CTkLabel(product_container, text="รายการสินค้าและต้นทุน", font=self.header_font_table).pack(anchor="w", pady=5, padx=10)
        
        self.products_frame = CTkFrame(product_container, fg_color="transparent")
        self.products_frame.pack(fill="x", expand=True, padx=10, pady=5)
        
        headers = ["สถานะ", "รหัสสินค้า", "ชื่อสินค้า", "คลัง", "แก้ไข", "จำนวน", "ต้นทุนหน่วย (ไม่รวม VAT)", "ส่วนลด", "น้ำหนัก/หน่วย (กก.)", "น้ำหนักรวม (กก.)", "ต้นทุนรวม", "ลบ"]
        col_weights = [2, 4, 6, 2, 1, 2, 2, 3, 2, 2, 3, 1]  

        for i, h_text in enumerate(headers):
            self.products_frame.grid_columnconfigure(i, weight=col_weights[i])
            CTkLabel(self.products_frame, text=h_text, font=self.header_font_table, fg_color="#E0E0E0").grid(row=0, column=i, padx=1, pady=1, sticky="nsew")
        
        self.product_rows.clear()
        self._add_product_row()
        
        buttons_frame = CTkFrame(product_container, fg_color="transparent")
        buttons_frame.pack(anchor="e", pady=10, padx=10)
        CTkButton(buttons_frame, text="เพิ่มรายการสินค้า", command=self._add_product_row).pack(side="left", padx=5)
    
    def _delete_product_row_by_index(self, index):
        if len(self.product_rows) <= 1:
            messagebox.showwarning("ไม่สามารถลบได้", "ต้องมีรายการสินค้าอย่างน้อย 1 แถว", parent=self)
            return
        
        if 0 <= index < len(self.product_rows):
            row_to_delete = self.product_rows[index]
            for widget in row_to_delete["widgets"]:
                widget.destroy()
            
            self.product_rows.pop(index)
            self._rearrange_product_rows()
            self._update_delete_button_commands()
            self._update_delete_buttons_state()
            self._update_summary()

    def _rearrange_product_rows(self):
        for idx, row_dict in enumerate(self.product_rows):
            self._grid_product_row(row_dict, idx)

    def _grid_product_row(self, row_dict, idx):
        """สินค้า 1 รายการใช้ 2 แถวกริด: แถวสินค้า และแถววันของ (โชว์เฉพาะสถานะ MT)"""
        delivery = row_dict["delivery"]
        for col, widget in enumerate(w for w in row_dict["widgets"] if w is not delivery):
            if widget.winfo_exists():
                widget.grid(row=idx * 2 + 1, column=col, padx=1, pady=1, sticky="ew")
        if delivery.winfo_exists():
            if row_dict["status_var"].get() == "MT":
                delivery.grid(row=idx * 2 + 2, column=0, columnspan=12, padx=1, pady=(0, 4), sticky="ew")
            else:
                delivery.grid_remove()

    def _on_item_status_changed(self, row_dict):
        if row_dict in self.product_rows and row_dict["delivery"].winfo_exists():
            self._grid_product_row(row_dict, self.product_rows.index(row_dict))

    def _update_delete_button_commands(self):
        for idx, row_dict in enumerate(self.product_rows):
            if "delete_button" in row_dict and row_dict["delete_button"].winfo_exists():
                row_dict["delete_button"].configure(
                    command=lambda i=idx: self._delete_product_row_by_index(i)
                )

    def _update_delete_buttons_state(self):
        has_only_one_row = len(self.product_rows) <= 1
        
        for row_dict in self.product_rows:
            if "delete_button" in row_dict and row_dict["delete_button"].winfo_exists():
                if has_only_one_row:
                    row_dict["delete_button"].configure(state="disabled")
                else:
                    row_dict["delete_button"].configure(state="normal")

    def _delete_last_product_row(self):
        if len(self.product_rows) > 1:
            last_row = self.product_rows.pop()
            for widget in last_row["widgets"]: widget.destroy()
            self._update_summary()
        else: messagebox.showwarning("ไม่สามารถลบได้", "ต้องมีรายการสินค้าอย่างน้อย 1 แถว", parent=self)
        
    def _add_product_row(self):
        row_num = len(self.product_rows) + 1
        
        product_name_var = tk.StringVar()
        warehouse_var = tk.StringVar()

        status_var = tk.StringVar(value="MT" if self.po_number_type_var.get() == "MT" else "Stock")
        status_menu = CTkOptionMenu(self.products_frame, variable=status_var, values=list(self.ITEM_STATUSES), **self.dropdown_style)
        
        product_code_entry = AutoCompleteEntry(
            self.products_frame, 
            completion_list=self.product_completion_data, 
            display_key='display',
            placeholder_text="Code"
        )

        product_name_entry = CTkEntry(self.products_frame, placeholder_text="Name", textvariable=product_name_var)
        warehouse_entry = CTkEntry(self.products_frame, placeholder_text="คลัง", textvariable=warehouse_var)

        warning_label = CTkLabel(self.products_frame, text="", width=10, font=CTkFont(size=12, slant="italic"), text_color="orange")
        qty_entry = NumericEntry(self.products_frame, placeholder_text="Qty")
        weight_entry = NumericEntry(self.products_frame, placeholder_text="kg/unit")
        price_entry = NumericEntry(self.products_frame, placeholder_text="price/unit")
        
        discount_frame = CTkFrame(self.products_frame, fg_color="transparent")
        discount_value_entry = NumericEntry(discount_frame)
        discount_value_entry.pack(side="left", fill="x", expand=True, padx=(0, 2))
        discount_type_var = tk.StringVar(value="บาท")
        discount_type_menu = CTkOptionMenu(discount_frame, variable=discount_type_var, values=["บาท", "%"], width=70, **self.dropdown_style)
        discount_type_menu.pack(side="left")

        total_weight_entry = CTkEntry(self.products_frame, state="readonly", fg_color="gray85")
        total_price_entry = CTkEntry(self.products_frame, state="readonly", fg_color="gray85")
        
        delete_button = CTkButton(
            self.products_frame, 
            text="❌", 
            width=40,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            command=lambda: self._delete_product_row_by_index(row_num - 1) 
        )
        
        widgets = [
            status_menu, product_code_entry, product_name_entry,
            warehouse_entry, warning_label, qty_entry, price_entry, 
            discount_frame, weight_entry, total_weight_entry, total_price_entry,
            delete_button 
        ]

        delivery_row = po_delivery.InlineDeliveryRow(self.products_frame, dropdown_style=self.dropdown_style)
        widgets.append(delivery_row)          # อยู่ใน widgets ด้วย เพื่อให้ถูกลบพร้อมแถวสินค้า
        
        row_dict = {
            "delivery": delivery_row,
            "status_var": status_var, "code": product_code_entry, "name": product_name_entry,
            "warehouse": warehouse_entry, "qty": qty_entry, "weight": weight_entry,
            "price": price_entry, "discount_entry": discount_value_entry,
            "discount_type_var": discount_type_var, "total_weight": total_weight_entry,
            "total_price": total_price_entry, "widgets": widgets,
            "warning_label": warning_label, "master_data": None,
            "name_var": product_name_var,
            "warehouse_var": warehouse_var,
            "delete_button": delete_button 
        }
        
        self.product_rows.append(row_dict)
        self._grid_product_row(row_dict, len(self.product_rows) - 1)
        status_var.trace_add("write", lambda *_args, r=row_dict: self._on_item_status_changed(r))
        
        product_code_entry.command = lambda selection_dict, r=row_dict: self._on_product_selected(selection_dict, r)

        product_name_var.trace_add("write", lambda *args, r=row_dict: self._check_for_override(r))
        warehouse_var.trace_add("write", lambda *args, r=row_dict: self._check_for_override(r))
        
        for entry in [qty_entry, weight_entry, price_entry, discount_value_entry]:
            entry.bind("<KeyRelease>", self._update_summary)
        discount_type_menu.configure(command=self._update_summary)
        
        self._update_delete_buttons_state()

    def _create_bottom_summary_frame(self, parent):
        bottom_container = CTkFrame(parent, fg_color="transparent")
        bottom_container.pack(fill="x", expand=True, padx=10, pady=10)
        bottom_container.grid_columnconfigure((0, 1, 2), weight=1, uniform="group1")

        shipping_frame = CTkFrame(bottom_container, fg_color="#D6D7D8", border_width=1)
        shipping_frame.grid(row=0, column=0, padx=(0, 5), sticky="nsew")
        shipping_frame.grid_columnconfigure(1, weight=1)
        self._populate_shipping_column(shipping_frame)

        summary_frame = CTkFrame(bottom_container, fg_color="#D6D7D8", border_width=1)
        summary_frame.grid(row=0, column=1, padx=5, sticky="nsew")
        summary_frame.grid_columnconfigure(1, weight=1)
        self._populate_summary_column(summary_frame)

        payment_frame = CTkFrame(bottom_container, fg_color="#D6D7D8", border_width=1)
        payment_frame.grid(row=0, column=2, padx=(5, 0), sticky="nsew")
        payment_frame.grid_columnconfigure(1, weight=1)
        self._populate_payment_column(payment_frame)

    def _populate_shipping_column(self, parent_frame):
        CTkLabel(parent_frame, text="ค่าจัดส่ง", font=self.header_font_table).grid(row=0, column=0, columnspan=2, padx=10, pady=5, sticky="w")

        CTkLabel(parent_frame, text="1.ค่าย้ายเข้าคลัง").grid(row=1, column=0, padx=10, pady=(5,0), sticky="w")
        CTkLabel(parent_frame, text="(ค่าย้าย )", font=CTkFont(size=11), text_color="#EF4444").grid(row=2, column=0, padx=10, pady=(0,5), sticky="nw")
        
        stock_cost_frame = CTkFrame(parent_frame, fg_color="transparent")
        stock_cost_frame.grid(row=1, column=1, rowspan=2, sticky="ew", padx=5, pady=2) 
        
        self.shipping_to_stock_cost_entry = NumericEntry(stock_cost_frame)
        self.shipping_to_stock_cost_entry.pack(side="left", fill="x", expand=True, padx=(0,5))
        self.shipping_to_stock_cost_entry.bind("<KeyRelease>", self._update_summary)

        stock_vat_radio_frame = CTkFrame(stock_cost_frame, fg_color="transparent")
        stock_vat_radio_frame.pack(side="left")
        CTkRadioButton(stock_vat_radio_frame, text="VAT", variable=self.shipping_to_stock_vat_var, value="VAT").pack(side="left")
        CTkRadioButton(stock_vat_radio_frame, text="CASH", variable=self.shipping_to_stock_vat_var, value="CASH").pack(side="left", padx=5)
        self.shipping_to_stock_vat_var.trace_add("write", self._update_summary)

        CTkLabel(parent_frame, text="VAT 7%:", font=self.entry_font).grid(row=3, column=0, padx=10, pady=5, sticky="w")
        self.shipping_to_stock_vat_display_entry = CTkEntry(parent_frame, textvariable=self.shipping_to_stock_vat_display_var, state="readonly", fg_color="gray85")
        self.shipping_to_stock_vat_display_entry.grid(row=3, column=1, sticky="ew", padx=5, pady=2)

        CTkLabel(parent_frame, text="หัก ณ ที่จ่าย:").grid(row=4, column=0, padx=10, pady=5, sticky="w")
        self.shipping_to_stock_wht_var.trace_add("write", self._update_summary)
        stock_wht_frame = CTkFrame(parent_frame, fg_color="transparent")
        stock_wht_frame.grid(row=4, column=1, sticky="ew", padx=5, pady=2)
        CTkRadioButton(stock_wht_frame, text="ไม่มีหัก", variable=self.shipping_to_stock_wht_var, value="ไม่มีหัก").pack(side="left", padx=(0,5))
        CTkRadioButton(stock_wht_frame, text="1%", variable=self.shipping_to_stock_wht_var, value="1%").pack(side="left", padx=5)
        CTkRadioButton(stock_wht_frame, text="3%", variable=self.shipping_to_stock_wht_var, value="3%").pack(side="left", padx=5)

        CTkLabel(parent_frame, text="ยอดหัก ณ ที่จ่าย:", font=self.entry_font).grid(row=5, column=0, padx=10, pady=5, sticky="w")
        self.shipping_to_stock_wht_display_entry = CTkEntry(parent_frame, textvariable=self.shipping_to_stock_wht_display_var, state="readonly", fg_color="gray85")
        self.shipping_to_stock_wht_display_entry.grid(row=5, column=1, sticky="ew", padx=5, pady=2)

        self.shipping_to_stock_date_selector = DateSelector(parent_frame, dropdown_style=self.dropdown_style)
        self.shipping_to_stock_date_selector.grid(row=6, column=1, sticky="w", padx=5, pady=2)
        
        self.shipping_to_stock_type_var = tk.StringVar(value="Aplus Logistic")
        stock_shipper_radio_frame = CTkFrame(parent_frame, fg_color="transparent")
        stock_shipper_radio_frame.grid(row=7, column=1, sticky="w", padx=5, pady=2)
        CTkRadioButton(stock_shipper_radio_frame, text="ซัพพลายเออร์จัดส่ง", variable=self.shipping_to_stock_type_var, value="ซัพพลายเออร์จัดส่ง", command=self._update_summary).pack(side="left")
        CTkRadioButton(stock_shipper_radio_frame, text="Aplus Logistic", variable=self.shipping_to_stock_type_var, value="Aplus Logistic", command=self._update_summary).pack(side="left", padx=5)
        CTkRadioButton(stock_shipper_radio_frame, text="Lalamove/Others", variable=self.shipping_to_stock_type_var, value="Lalamove/Others", command=self._update_summary).pack(side="left", padx=5)
        
        stock_driver_frame = CTkFrame(parent_frame, fg_color="transparent")
        stock_driver_frame.grid(row=8, column=1, sticky="ew", padx=5, pady=2)
        
        self.shipping_to_stock_driver_entry = CTkEntry(stock_driver_frame, placeholder_text="ชื่อคนขับ / บริษัทขนส่ง")
        self.shipping_to_stock_driver_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        
        self.shipping_to_stock_plate_entry = CTkEntry(stock_driver_frame, placeholder_text="ทะเบียนรถ", width=120)
        self.shipping_to_stock_plate_entry.pack(side="left")

        self.shipping_to_stock_notes_entry = CTkEntry(parent_frame, placeholder_text="หมายเหตุเพิ่มเติม...")
        self.shipping_to_stock_notes_entry.grid(row=9, column=1, sticky="ew", padx=5, pady=2)

        CTkFrame(parent_frame, height=2, fg_color="gray90").grid(row=10, column=0, columnspan=2, sticky="ew", pady=10, padx=10)

        CTkLabel(parent_frame, text="2.ค่าจัดส่งลูกค้า").grid(row=11, column=0, padx=10, pady=(5,0), sticky="w")
        CTkLabel(parent_frame, text="(ค่ารถ)", font=CTkFont(size=11), text_color="#EF4444").grid(row=12, column=0, padx=10, pady=(0,5), sticky="nw")

        site_cost_frame = CTkFrame(parent_frame, fg_color="transparent")
        site_cost_frame.grid(row=11, column=1, rowspan=2, sticky="ew", padx=5, pady=2)

        self.shipping_to_site_cost_entry = NumericEntry(site_cost_frame)
        self.shipping_to_site_cost_entry.pack(side="left", fill="x", expand=True, padx=(0,5))
        self.shipping_to_site_cost_entry.bind("<KeyRelease>", self._update_summary)

        site_vat_radio_frame = CTkFrame(site_cost_frame, fg_color="transparent")
        site_vat_radio_frame.pack(side="left")
        CTkRadioButton(site_vat_radio_frame, text="VAT", variable=self.shipping_to_site_vat_var, value="VAT").pack(side="left")
        CTkRadioButton(site_vat_radio_frame, text="CASH", variable=self.shipping_to_site_vat_var, value="CASH").pack(side="left", padx=5)
        self.shipping_to_site_vat_var.trace_add("write", self._update_summary)

        CTkLabel(parent_frame, text="VAT 7%:", font=self.entry_font).grid(row=13, column=0, padx=10, pady=5, sticky="w")
        self.shipping_to_site_vat_display_entry = CTkEntry(parent_frame, textvariable=self.shipping_to_site_vat_display_var, state="readonly", fg_color="gray85")
        self.shipping_to_site_vat_display_entry.grid(row=13, column=1, sticky="ew", padx=5, pady=2)

        CTkLabel(parent_frame, text="หัก ณ ที่จ่าย:").grid(row=14, column=0, padx=10, pady=5, sticky="w")
        self.shipping_to_site_wht_var.trace_add("write", self._update_summary)
        site_wht_frame = CTkFrame(parent_frame, fg_color="transparent")
        site_wht_frame.grid(row=14, column=1, sticky="ew", padx=5, pady=2)
        CTkRadioButton(site_wht_frame, text="ไม่มีหัก", variable=self.shipping_to_site_wht_var, value="ไม่มีหัก").pack(side="left", padx=(0,5))
        CTkRadioButton(site_wht_frame, text="1%", variable=self.shipping_to_site_wht_var, value="1%").pack(side="left", padx=5)
        CTkRadioButton(site_wht_frame, text="3%", variable=self.shipping_to_site_wht_var, value="3%").pack(side="left", padx=5)

        CTkLabel(parent_frame, text="ยอดหัก ณ ที่จ่าย:", font=self.entry_font).grid(row=15, column=0, padx=10, pady=5, sticky="w")
        self.shipping_to_site_wht_display_entry = CTkEntry(parent_frame, textvariable=self.shipping_to_site_wht_display_var, state="readonly", fg_color="gray85")
        self.shipping_to_site_wht_display_entry.grid(row=15, column=1, sticky="ew", padx=5, pady=2)

        self.shipping_to_site_date_selector = DateSelector(parent_frame, dropdown_style=self.dropdown_style)
        self.shipping_to_site_date_selector.grid(row=16, column=1, sticky="w", padx=5, pady=2)
        
        self.shipping_to_site_type_var = tk.StringVar(value="Aplus Logistic")
        site_shipper_radio_frame = CTkFrame(parent_frame, fg_color="transparent")
        site_shipper_radio_frame.grid(row=17, column=1, sticky="w", padx=5, pady=2)
        CTkRadioButton(site_shipper_radio_frame, text="ซัพพลายเออร์จัดส่ง", variable=self.shipping_to_site_type_var, value="ซัพพลายเออร์จัดส่ง", command=self._update_summary).pack(side="left")
        CTkRadioButton(site_shipper_radio_frame, text="Aplus Logistic", variable=self.shipping_to_site_type_var, value="Aplus Logistic", command=self._update_summary).pack(side="left", padx=5)
        CTkRadioButton(site_shipper_radio_frame, text="Lalamove/Others", variable=self.shipping_to_site_type_var, value="Lalamove/Others", command=self._update_summary).pack(side="left", padx=5)

        site_driver_frame = CTkFrame(parent_frame, fg_color="transparent")
        site_driver_frame.grid(row=18, column=1, sticky="ew", padx=5, pady=2)
        
        self.shipping_to_site_driver_entry = CTkEntry(site_driver_frame, placeholder_text="ชื่อคนขับ / บริษัทขนส่ง")
        self.shipping_to_site_driver_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        
        self.shipping_to_site_plate_entry = CTkEntry(site_driver_frame, placeholder_text="ทะเบียนรถ", width=120)
        self.shipping_to_site_plate_entry.pack(side="left")

        self.shipping_to_site_notes_entry = CTkEntry(parent_frame, placeholder_text="หมายเหตุเพิ่มเติม...")
        self.shipping_to_site_notes_entry.grid(row=19, column=1, sticky="ew", padx=5, pady=2)
        
        CTkFrame(parent_frame, height=2, fg_color="gray90").grid(row=20, column=0, columnspan=2, sticky="ew", pady=10, padx=10)

    def _populate_payment_column(self, parent_frame):
        parent_frame.grid_columnconfigure(1, weight=1)
        self.payment_entries.clear()

        self.bank_list = [
            "ระบุเอง", "BBL", "KBANK", "KTB", "SCB", "TTB", "BAY", "GSB", "BAAC", "UOB", "CIMB"
        ]

        CTkLabel(parent_frame, text="การชำระซัพพลายเออร์", font=self.header_font_table).grid(row=0, column=0, columnspan=2, padx=10, pady=5, sticky="w")

        def create_payment_entry_frame(label_text, row_index, payment_type, has_percent_dropdown=False):
            p_frame = CTkFrame(parent_frame, fg_color="transparent")
            p_frame.grid(row=row_index, column=0, columnspan=2, sticky="ew", padx=5, pady=2)
            p_frame.grid_columnconfigure(1, weight=1)

            CTkLabel(p_frame, text=label_text, font=self.label_font).grid(row=0, column=0, sticky="w", pady=2)
            amount_frame = CTkFrame(p_frame, fg_color="transparent")
            amount_frame.grid(row=0, column=1, sticky="ew")
            
            percent_var = None
            if has_percent_dropdown:
                percent_var = tk.StringVar(value="ระบุยอดเอง")
                p_percent = CTkOptionMenu(amount_frame, variable=percent_var, values=["ระบุยอดเอง", "30%", "50%", "100%"], width=120)
                p_percent.pack(side="left", padx=(0, 5))
            
            p_amount = NumericEntry(amount_frame)
            p_amount.pack(side="left", fill="x", expand=True)
            
            CTkLabel(p_frame, text="ธนาคาร:").grid(row=1, column=0, sticky="w", pady=2)
            bank_frame = CTkFrame(p_frame, fg_color="transparent")
            bank_frame.grid(row=1, column=1, sticky="ew")
            bank_frame.grid_columnconfigure(0, weight=1); bank_frame.grid_columnconfigure(1, weight=1)

            p_bank = CTkOptionMenu(bank_frame, values=self.bank_list, **self.dropdown_style)
            p_bank.grid(row=0, column=0, sticky="ew", padx=(0, 5))

            p_account = CTkEntry(bank_frame, placeholder_text="เลขที่บัญชี...")
            p_account.grid(row=0, column=1, sticky="ew")
            
            CTkLabel(p_frame, text="ประเภทบัญชี:").grid(row=2, column=0, sticky="w", pady=2)
            
            acc_type_var = tk.StringVar(value="ออมทรัพย์")
            p_acc_type = CTkOptionMenu(
                p_frame, 
                variable=acc_type_var, 
                values=["ออมทรัพย์", "กระแสรายวัน"],
                **self.dropdown_style
            )
            p_acc_type.grid(row=2, column=1, sticky="w", pady=2) 

            p_date = None
            if payment_type in ["Payment 1", "Payment 2"]:
                CTkLabel(p_frame, text="วันที่ชำระ:").grid(row=3, column=0, sticky="w", pady=2)
                p_date = DateSelector(p_frame, dropdown_style=self.dropdown_style)
                p_date.grid(row=3, column=1, sticky="ew")

            p_amount.bind("<KeyRelease>", self._update_summary)
            if has_percent_dropdown:
                p_percent.configure(command=lambda val, pv=percent_var, pa=p_amount: self._calculate_payment_from_percentage(val, pv, pa))

            return p_amount, p_date, percent_var, p_bank, p_account, acc_type_var 

        p1_amount, p1_date, self.payment1_percent_var, p1_bank, p1_account, p1_acc_type = create_payment_entry_frame("1.มัดจำ:", 1, payment_type="Payment 1", has_percent_dropdown=True)
        p2_amount, p2_date, self.payment2_percent_var, p2_bank, p2_account, p2_acc_type = create_payment_entry_frame("2.มัดจำ:", 2, payment_type="Payment 2", has_percent_dropdown=True)

        CTkLabel(parent_frame, text="ยอดรวมมัดจำ:", font=self.label_font).grid(row=3, column=0, padx=5, pady=8, sticky="w")
        total_deposit_entry = CTkEntry(parent_frame, textvariable=self.total_deposit_var, state="readonly", fg_color="gray85")
        total_deposit_entry.grid(row=3, column=1, sticky="ew", pady=8, padx=5)

        CTkLabel(parent_frame, text="ยอดค้าง:", font=self.label_font).grid(row=4, column=0, padx=5, pady=8, sticky="w")
        self.balance_due_entry = CTkEntry(parent_frame, textvariable=self.balance_due_var, state="readonly", fg_color="gray85")
        self.balance_due_entry.grid(row=4, column=1, sticky="ew", pady=8, padx=5)
        
        fp_amount, fp_date, _, fp_bank, fp_account, fp_acc_type = create_payment_entry_frame("ชำระเต็ม:", 5, payment_type="Full Payment")
        cn_amount, cn_date, _, cn_bank, cn_account, cn_acc_type = create_payment_entry_frame("CN/คืนส่วนลด:", 6, payment_type="CN Refund")

        self.payment_entries["Payment 1"] = {
            "amount": p1_amount, "date": p1_date, "percent_var": self.payment1_percent_var, 
            "bank_menu": p1_bank, "account_entry": p1_account, "acc_type_var": p1_acc_type
        }
        self.payment_entries["Payment 2"] = {
            "amount": p2_amount, "date": p2_date, "percent_var": self.payment2_percent_var, 
            "bank_menu": p2_bank, "account_entry": p2_account, "acc_type_var": p2_acc_type
        }
        self.payment_entries["Full Payment"] = {
            "amount": fp_amount, "date": fp_date, 
            "bank_menu": fp_bank, "account_entry": fp_account, "acc_type_var": fp_acc_type
        }
        self.payment_entries["CN Refund"] = {
            "amount": cn_amount, "date": cn_date, 
            "bank_menu": cn_bank, "account_entry": cn_account, "acc_type_var": cn_acc_type
        }
    
    def _populate_summary_column(self, parent_frame):
        CTkLabel(parent_frame, text="ค่าบริการตัด/เจาะ:").grid(row=0, column=0, padx=10, pady=2, sticky="w")
        
        cutting_cost_frame = CTkFrame(parent_frame, fg_color="transparent")
        cutting_cost_frame.grid(row=0, column=1, sticky="ew", padx=5, pady=2)
        
        self.cutting_cost_entry = NumericEntry(cutting_cost_frame)
        self.cutting_cost_entry.pack(side="left", fill="x", expand=True, padx=(0,5))
        self.cutting_cost_entry.bind("<KeyRelease>", self._update_summary)

        cutting_vat_radio_frame = CTkFrame(cutting_cost_frame, fg_color="transparent")
        cutting_vat_radio_frame.pack(side="left")
        CTkRadioButton(cutting_vat_radio_frame, text="VAT", variable=self.cutting_vat_var, value="VAT").pack(side="left")
        CTkRadioButton(cutting_vat_radio_frame, text="CASH", variable=self.cutting_vat_var, value="CASH").pack(side="left", padx=5)
        self.cutting_vat_var.trace_add("write", self._update_summary)

        CTkLabel(parent_frame, text="VAT 7%:").grid(row=1, column=0, padx=10, pady=2, sticky="w")
        self.cutting_vat_display_entry = CTkEntry(parent_frame, textvariable=self.cutting_vat_display_var, state="readonly", fg_color="gray85")
        self.cutting_vat_display_entry.grid(row=1, column=1, sticky="ew", padx=5, pady=2)

        CTkLabel(parent_frame, text="หัก ณ ที่จ่าย:").grid(row=2, column=0, padx=10, pady=2, sticky="w")
        
        cutting_wht_frame = CTkFrame(parent_frame, fg_color="transparent")
        cutting_wht_frame.grid(row=2, column=1, sticky="ew", padx=5, pady=2)
        CTkRadioButton(cutting_wht_frame, text="ไม่มีหัก", variable=self.cutting_wht_var, value="No").pack(side="left")
        CTkRadioButton(cutting_wht_frame, text="1%", variable=self.cutting_wht_var, value="1%").pack(side="left", padx=5)
        CTkRadioButton(cutting_wht_frame, text="3%", variable=self.cutting_wht_var, value="3%").pack(side="left", padx=5)
        self.cutting_wht_var.trace_add("write", self._update_summary)

        CTkLabel(parent_frame, text="ยอดหัก ณ ที่จ่าย:").grid(row=3, column=0, padx=10, pady=2, sticky="w")
        self.cutting_wht_display_entry = CTkEntry(parent_frame, textvariable=self.cutting_wht_display_var, state="readonly", fg_color="gray85")
        self.cutting_wht_display_entry.grid(row=3, column=1, sticky="ew", padx=5, pady=2)

        CTkLabel(parent_frame, text="รวมค่าบริการ:").grid(row=4, column=0, padx=10, pady=2, sticky="w")
        self.cutting_total_display_entry = CTkEntry(parent_frame, textvariable=self.cutting_total_display_var, state="readonly", fg_color="#F3E8FF", font=CTkFont(weight="bold"))
        self.cutting_total_display_entry.grid(row=4, column=1, sticky="ew", padx=5, pady=2)

        self.cutting_remark_entry = CTkEntry(parent_frame, placeholder_text="หมายเหตุตัด/เจาะ...")
        self.cutting_remark_entry.grid(row=5, column=1, sticky="ew", padx=5, pady=5)

        CTkFrame(parent_frame, height=2, fg_color="gray90").grid(row=6, column=0, columnspan=2, sticky="ew", pady=10, padx=10)

        CTkLabel(parent_frame, text="สรุปต้นทุน", font=self.header_font_table).grid(row=7, column=0, columnspan=2, padx=10, pady=5, sticky="w")

        row_idx = 8 

        def _create_summary_row(parent, label_text, row):
            CTkLabel(parent, text=label_text).grid(row=row, column=0, sticky="w", padx=10, pady=5)
            entry = CTkEntry(parent, state="readonly", fg_color="gray85")
            entry.grid(row=row, column=1, sticky="ew", padx=5, pady=5)
            return entry

        self.total_weight_summary_entry = _create_summary_row(parent_frame, "น้ำหนักรวมทั้งหมด (กก.)", row_idx)
        self.total_cost_entry = _create_summary_row(parent_frame, "ยอดต้นทุนรวมของ PO (ไม่รวม VAT)", row_idx + 1)

        CTkLabel(parent_frame, text="ส่วนลดท้ายบิล:").grid(row=row_idx + 2, column=0, sticky="w", padx=10, pady=5)
        self.end_of_bill_discount_entry = NumericEntry(parent_frame)
        self.end_of_bill_discount_entry.grid(row=row_idx + 2, column=1, sticky="ew", padx=5, pady=5)
        self.end_of_bill_discount_entry.bind("<KeyRelease>", self._update_summary)

        self.vat3_checkbox = CTkCheckBox(parent_frame, text="หัก ณ ที่จ่าย 3%", command=self._update_summary)
        self.vat3_checkbox.grid(row=row_idx + 3, column=0, sticky="w", padx=10, pady=2)
        self.vat3_entry = CTkEntry(parent_frame, state="readonly", fg_color="gray85")
        self.vat3_entry.grid(row=row_idx + 3, column=1, sticky="ew", padx=5, pady=5)

        self.vat_checkbox = CTkCheckBox(parent_frame, text="Vat 7%", command=self._update_summary)
        self.vat_checkbox.grid(row=row_idx + 4, column=0, sticky="w", padx=10, pady=2)
        self.vat_checkbox.select()
        self.vat7_entry = CTkEntry(parent_frame, state="readonly", fg_color="gray85")
        self.vat7_entry.grid(row=row_idx + 4, column=1, sticky="ew", padx=5, pady=5)

        self.grand_total_with_vat_entry = _create_summary_row(parent_frame, "ยอดรวมใบแจ้งหนี้ (รวม VAT)", row_idx + 5)

        self.separate_shipping_entry = _create_summary_row(parent_frame, "ค่าจัดส่งต้นทุน - ชำระแยก", row_idx + 6)
        self.separate_shipping_entry.configure(text_color="#F97316", font=(self.entry_font.cget("family"), 12, "bold"))
        
        self.grand_total_payable_entry = CTkEntry(parent_frame, state="readonly", fg_color="#D1FAE5", text_color="#065F46", font=(self.entry_font.cget("family"), 16, "bold"), border_color="#10B981", border_width=2)
        CTkLabel(parent_frame, text="ยอดรวมที่ต้องชำระซัพพลายเออร์").grid(row=row_idx+6, column=0, sticky="w", padx=10, pady=5)
        self.grand_total_payable_entry.grid(row=row_idx+6, column=1, sticky="ew", padx=5, pady=5)

    def _create_footer_frame(self, parent):
        footer = CTkFrame(parent, fg_color="transparent")
        footer.pack(fill="x", expand=True, padx=10, pady=15)
        btn_config = {"corner_radius": 8, "font": (self.label_font.cget("family"), 12)}

        CTkButton(
            footer, text="🗑️ ล้างฟอร์ม PO", 
            command=self.handle_clear_button_press, 
            fg_color="transparent", border_color="#EF4444", text_color="#EF4444", border_width=2, hover_color="#FEE2E2",
            corner_radius=8, font=(self.label_font.cget("family"), 12)
        ).pack(side="left", padx=5)

        CTkButton(footer, text="📄 พิมพ์ใบสั่งซื้อ (PO)", command=self._open_so_selection_dialog, fg_color="#7C3AED", **btn_config).pack(side="left", padx=5, expand=True, fill="x")
        
        self.save_draft_button = CTkButton(footer, text="💾 บันทึกฉบับร่าง (Save Draft)", command=lambda: self._save_po('Draft'), **btn_config)
        self.save_draft_button.pack(side="left", padx=5, expand=True, fill="x")
        
        CTkButton(footer, text="📤 ขออนุมัติ...", command=self._open_submit_po_dialog, fg_color="#16A34A", **btn_config).pack(side="left", padx=5, expand=True, fill="x")
    
    def _open_submit_po_dialog(self):
        SubmitPODialog(self, self)

    def _print_selected_po(self, po_id):
        conn = self.app_container.get_connection()
        try:
            query = """
                SELECT
                    po.po_number, po.rr_number, po.department, po.supplier_name, po.credit_term, po.po_mode,
                    po.wht_3_percent_amount AS wht_3_percent_po, po.vat_7_percent_amount AS vat_7_percent_po,
                    po.grand_total AS grand_total_vat_po, po.total_cost,
                    
                    po.shipping_to_stock_cost, po.shipping_to_site_cost, po.shipping_to_stock_shipper,
                    po.shipping_to_site_shipper, po.shipping_to_stock_wht_type, po.shipping_to_site_wht_type,
                    
                    po.cutting_cost, po.cutting_vat_type, po.cutting_vat_amount, po.cutting_wht_type,
                    po.cutting_wht_amount, po.cutting_remark,
                    
                    c.so_number, c.bill_date, c.commission_month, c.commission_year, c.customer_name,
                    c.credit_term, c.sales_service_amount, c.credit_card_fee, c.cutting_drilling_fee, 
                    c.transfer_fee, c.wht_3_percent, c.other_service_fee, c.marketing_fee, c.brokerage_fee,
                    c.shipping_cost, c.coupons, c.giveaways, c.payment1_amount, c.payment1_date,
                    c.payment1_method, c.payment2_amount, c.payment2_date, c.payment2_method,
                    c.total_payment_amount, c.balance_due, c.cash_actual_payment, c.cash_product_input,
                    c.cash_service_total, c.cash_required_total, c.delivery_type, c.pickup_location,
                    c.relocation_cost, c.date_to_warehouse, c.date_to_customer, c.pickup_registration,
                    c.sales_service_vat_option, c.credit_card_fee_vat_option, c.cutting_drilling_fee_vat_option,
                    c.other_service_fee_vat_option, c.shipping_vat_option,

                    u_po.sale_name AS user_name, u_so.sale_name AS sale_name
                    
                FROM purchase_orders po
                LEFT JOIN commissions c ON po.so_number = c.so_number
                LEFT JOIN sales_users u_po ON po.user_key = u_po.sale_key
                LEFT JOIN sales_users u_so ON c.sale_key = u_so.sale_key
                WHERE po.id = %s
                LIMIT 1;
            """

            po_df = pd.read_sql_query(query, self.pg_engine, params=(po_id,))

            if po_df.empty:
                messagebox.showerror("Error", "ไม่พบข้อมูล PO ที่เลือก", parent=self)
                return
            header_data = po_df.iloc[0].to_dict()

            items_df = pd.read_sql_query("SELECT * FROM purchase_order_items WHERE purchase_order_id = %s ORDER BY id", self.pg_engine, params=(po_id,))
            items_data = items_df.to_dict('records')

            payments_df = pd.read_sql_query("SELECT * FROM purchase_order_payments WHERE purchase_order_id = %s ORDER BY id", self.pg_engine, params=(po_id,))
            payments_data = payments_df.to_dict('records')
            
            formatted_data = {
                "header": header_data,
                "items": items_data,
                "payments": payments_data
            }
            
            self.app_container.generate_single_po_document(po_id)

        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"เกิดข้อผิดพลาดในการดึงข้อมูลเพื่อพิมพ์: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

    def _gather_form_data(self, *args):
        self._update_summary()
        
        header_data = {
            'so_number': self.so_entry.get().split('|')[0].strip() if '|' in self.so_entry.get() else self.so_entry.get().strip(),
            'po_number': self.po_number_input_var.get().strip(),
            'rr_number': self.rr_number_var.get(),
            'department': self.department_entry.get().strip(),
            'pur_order': self.pur_order_entry.get().strip(),
            'supplier_name': self.supplier_name_combo.get(),
            'supplier_code': self.supplier_code_entry.get(),
            'credit_term': self.credit_term_entry.get(),
            'po_mode': self.po_mode_var.get(), 
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            
            # --- Stock ---
            'shipping_to_stock_cost': utils.convert_to_float(self.shipping_to_stock_cost_entry.get()),
            'shipping_to_stock_vat_type': self.shipping_to_stock_vat_var.get(),
            'shipping_to_stock_wht_type': self.shipping_to_stock_wht_var.get(),
            'shipping_to_stock_wht_amount': utils.convert_to_float(self.shipping_to_stock_wht_display_var.get()),
            'shipping_to_stock_date': self.shipping_to_stock_date_selector.get_date(),
            'shipping_to_stock_shipper': self.shipping_to_stock_type_var.get(),
            'shipping_to_stock_driver': self.shipping_to_stock_driver_entry.get(), 
            'shipping_to_stock_plate': self.shipping_to_stock_plate_entry.get(),   
            'shipping_to_stock_notes': self.shipping_to_stock_notes_entry.get(),
            
            # --- Site ---
            'shipping_to_site_cost': utils.convert_to_float(self.shipping_to_site_cost_entry.get()),
            'shipping_to_site_vat_type': self.shipping_to_site_vat_var.get(),
            'shipping_to_site_wht_type': self.shipping_to_site_wht_var.get(),
            'shipping_to_site_wht_amount': utils.convert_to_float(self.shipping_to_site_wht_display_var.get()),
            'shipping_to_site_date': self.shipping_to_site_date_selector.get_date(),
            'shipping_to_site_shipper': self.shipping_to_site_type_var.get(),
            'shipping_to_site_driver': self.shipping_to_site_driver_entry.get(),   
            'shipping_to_site_plate': self.shipping_to_site_plate_entry.get(),     
            'shipping_to_site_notes': self.shipping_to_site_notes_entry.get(),
            
            # --- Cutting ---
            'cutting_cost': utils.convert_to_float(self.cutting_cost_entry.get()),
            'cutting_vat_type': self.cutting_vat_var.get(),
            'cutting_vat_amount': utils.convert_to_float(self.cutting_vat_display_var.get()),
            'cutting_wht_type': self.cutting_wht_var.get(),
            'cutting_wht_amount': utils.convert_to_float(self.cutting_wht_display_var.get()),
            'cutting_remark': self.cutting_remark_entry.get(),
            
            # --- Totals ---
            'total_cost': utils.convert_to_float(self.total_cost_entry.get()),
            'total_weight': utils.convert_to_float(self.total_weight_summary_entry.get()),
            'bill_discount': utils.convert_to_float(self.end_of_bill_discount_entry.get()),
            'wht_3_percent_checked': bool(self.vat3_checkbox.get()),
            'wht_3_percent_amount': utils.convert_to_float(self.vat3_entry.get()),
            'vat_7_percent_checked': bool(self.vat_checkbox.get()),
            'vat_7_percent_amount': utils.convert_to_float(self.vat7_entry.get()),
            'grand_total': utils.convert_to_float(self.grand_total_payable_entry.get())
        }

        if hasattr(self, 'proxy_user_key') and self.proxy_user_key:
            header_data['user_key'] = self.user_key
            header_data['proxy_user_key'] = self.proxy_user_key
        else:
            header_data['user_key'] = self.user_key
            header_data['proxy_user_key'] = None
        
        items_data = []
        for row in self.product_rows:
            if row["name"].get().strip():
                items_data.append({
                    "product_name": row["name"].get().strip(),
                    "status": row["status_var"].get(),
                    "product_code": row["code"].get().strip(),
                    "warehouse": row["warehouse"].get().strip(),
                    "quantity": utils.convert_to_float(row["qty"].get()),
                    "weight_per_unit": utils.convert_to_float(row["weight"].get()),
                    "unit_price": utils.convert_to_float(row["price"].get()),
                    "discount_value": utils.convert_to_float(row["discount_entry"].get()),
                    "discount_type": row["discount_type_var"].get(),
                    "total_weight": utils.convert_to_float(row["total_weight"].get()),
                    "total_price": utils.convert_to_float(row["total_price"].get())
                })
        
        payments_data = []
        for p_type, p_widgets in self.payment_entries.items():
            amount = utils.convert_to_float(p_widgets["amount"].get())
            if amount > 0:
                payment_date = p_widgets["date"].get_date() if p_widgets.get("date") else datetime.now()
                payments_data.append({
                    "payment_type": p_type,
                    "amount": amount,
                    "payment_date": payment_date,
                    "bank_name": p_widgets["bank_menu"].get(),
                    "bank_account_number": p_widgets["account_entry"].get(),
                    "bank_account_type": p_widgets["acc_type_var"].get() 
                })
        
        return {"header": header_data, "items": items_data, "payments": payments_data}

    def _save_po(self, status):
        # ── กัน double-click / กดซ้ำ ──────────────────────────────────────────
        if getattr(self, '_po_saving', False):
            return
        self._po_saving = True
        # ─────────────────────────────────────────────────────────────────────

        form_data = self._gather_form_data()
        header, items, payments = form_data.get('header', {}), form_data.get('items', []), form_data.get('payments', [])

        if not header.get("so_number"):
            messagebox.showwarning("ข้อมูลไม่ครบถ้วน", "กรุณาเลือก SO Number ก่อนทำการบันทึก", parent=self)
            self._po_saving = False
            return
        if not header.get("supplier_name"):
             messagebox.showwarning("ข้อมูลไม่ครบถ้วน", "กรุณากรอก Supplier ก่อนบันทึก", parent=self)
             self._po_saving = False
             return
        if not items:
            messagebox.showwarning("ข้อมูลไม่ครบถ้วน", "กรุณาเพิ่มสินค้าอย่างน้อย 1 รายการก่อนบันทึก", parent=self)
            self._po_saving = False
            return
        if status == 'Pending Approval' and not header.get("po_number"):
            messagebox.showwarning("ข้อมูลไม่ครบถ้วน", "กรุณากรอก PO/ST Number ก่อนส่งอนุมัติ", parent=self)
            self._po_saving = False
            return

        # --- ตรวจสอบ core ของ PO ต้องตรงกับ SO ---
        po_number_to_check = header.get("po_number", "").strip()
        so_number_to_check = header.get("so_number", "").strip()
        if po_number_to_check and so_number_to_check:
            so_core = self._extract_po_core(so_number_to_check)
            po_core = self._extract_po_core(po_number_to_check)
            if so_core and po_core and so_core != po_core:
                messagebox.showerror(
                    "เลข PO ไม่ถูกต้อง",
                    f"เลข PO ไม่ตรงกับ SO ที่เลือก\n\n"
                    f"SO: {so_number_to_check}  →  core: {so_core}\n"
                    f"PO: {po_number_to_check}  →  core: {po_core}\n\n"
                    f"ตัวอย่างที่ถูกต้อง: PO{so_core} หรือ ST{so_core}",
                    parent=self
                )
                self._po_saving = False
                return

        delivery_entries, delivery_error = self._gather_delivery_entries()
        if delivery_error:
            messagebox.showwarning("วันของ (MT) ไม่ถูกต้อง", delivery_error, parent=self)
            self._po_saving = False
            return

        loading_label = show_loading_message(self, f"กำลังบันทึก PO สถานะ '{status}'...")

        save_buttons = self._find_save_buttons(); self._disable_buttons(save_buttons)
    
        def save_work():
            conn = self.app_container.get_connection()
            try:
                with conn.cursor() as cursor:
                    # ล็อกระดับ transaction คีย์ด้วย so_number กันไม่ให้การบันทึก PO 2 ครั้งพร้อมกัน
                    # (เช่น กดปุ่ม 2 หน้าต่าง/2 คนพร้อมกัน) แซงกันจนตรวจสอบ PO ซ้ำไม่เจอ (race condition)
                    # ที่เคยทำให้เกิดแถวซ้ำ เช่น PO6903TG108A มี 2 id พร้อมกัน
                    lock_key = (header.get("so_number") or "").strip()
                    if lock_key:
                        cursor.execute("SELECT pg_advisory_xact_lock(hashtext(%s))", (lock_key,))
                        if cur_is_so_paid(cursor, lock_key):
                            raise ValueError(LOCK_MSG)

                    if not self.editing_po_id:
                        cursor.execute("""
                            SELECT id FROM purchase_orders
                            WHERE so_number = %s AND supplier_name = %s
                        """, (header.get("so_number"), header.get("supplier_name")))

                        if cursor.fetchone():
                            raise ValueError(f"มี PO สำหรับ SO '{header.get('so_number')}' และ Supplier '{header.get('supplier_name')}' นี้อยู่แล้ว")

                        # ตรวจสอบ po_number ซ้ำ (ต่างซัพ ต่าง SO ก็ซ้ำไม่ได้)
                        po_num_input = header.get("po_number", "").strip()
                        if po_num_input:
                            cursor.execute("SELECT id, so_number, supplier_name FROM purchase_orders WHERE po_number = %s", (po_num_input,))
                            dup = cursor.fetchone()
                            if dup:
                                raise ValueError(f"เลข PO '{po_num_input}' ถูกใช้ไปแล้ว\n(SO: {dup[1]} | Supplier: {dup[2]})\nกรุณาใช้เลข PO อื่น")

                    if status == 'Pending Approval':
                        header['status'] = 'Pending Approval'; header['approval_status'] = 'Pending Mgr 1'
                    else:
                        header['status'] = 'Draft'; header['approval_status'] = 'Draft'

                    cursor.execute("SELECT column_name FROM information_schema.columns WHERE table_name = 'purchase_orders'")
                    db_columns = {row[0] for row in cursor.fetchall()}
                    
                    if self.editing_po_id:
                        # ตรวจสอบก่อนว่า PO ยังมีอยู่จริง (ป้องกัน FK error จาก stale editing_po_id)
                        cursor.execute("SELECT id FROM purchase_orders WHERE id = %s", (self.editing_po_id,))
                        if not cursor.fetchone():
                            raise ValueError(f"ไม่พบ PO ID {self.editing_po_id} ในระบบ (อาจถูกลบไปแล้ว)\nกรุณาล้างฟอร์มแล้วเริ่มสร้าง PO ใหม่อีกครั้ง")

                        # ตรวจสอบ po_number ซ้ำกับ PO ใบอื่น (ไม่นับตัวเอง)
                        po_num_input = header.get("po_number", "").strip()
                        if po_num_input:
                            cursor.execute("SELECT id, so_number, supplier_name FROM purchase_orders WHERE po_number = %s AND id != %s", (po_num_input, self.editing_po_id))
                            dup = cursor.fetchone()
                            if dup:
                                raise ValueError(f"เลข PO '{po_num_input}' ถูกใช้ไปแล้วโดย PO ใบอื่น\n(SO: {dup[1]} | Supplier: {dup[2]})\nกรุณาใช้เลข PO อื่น")

                        header.pop('user_key', None); header.pop('timestamp', None)
                        filtered_header = {k: v for k, v in header.items() if k in db_columns}
                        set_clause_formatted = ", ".join([f'"{k}" = %s' for k in filtered_header.keys()])
                        params = list(filtered_header.values()) + [self.editing_po_id]
                        cursor.execute(f"UPDATE purchase_orders SET {set_clause_formatted} WHERE id = %s", params)
                        new_po_id = self.editing_po_id
                    else:
                        filtered_header = {k: v for k, v in header.items() if k in db_columns}
                        cols = ", ".join([f'"{k}"' for k in filtered_header.keys()])
                        placeholders = ", ".join(["%s"] * len(filtered_header))
                        cursor.execute(f"INSERT INTO purchase_orders ({cols}) VALUES ({placeholders}) RETURNING id", list(filtered_header.values()))
                        new_po_id = cursor.fetchone()[0]
                    
                    cursor.execute("DELETE FROM purchase_order_items WHERE purchase_order_id = %s", (new_po_id,))
                    cursor.execute("DELETE FROM purchase_order_payments WHERE purchase_order_id = %s", (new_po_id,))
                    
                    if items:
                        items_values = [(new_po_id, item['product_name'], item['status'], item['product_code'], item['warehouse'], item['quantity'], item['weight_per_unit'], item['unit_price'], item['discount_value'], item['discount_type'], item['total_weight'], item['total_price']) for item in items]
                        psycopg2.extras.execute_values(cursor, "INSERT INTO purchase_order_items (purchase_order_id, product_name, status, product_code, warehouse, quantity, weight_per_unit, unit_price, discount_value, discount_type, total_weight, total_price) VALUES %s", items_values)

                    if delivery_entries:      # วัน B/C ของรายการ MT เก็บในตารางแยก อยู่ transaction เดียวกับ PO
                        po_delivery.save_from_form(cursor.connection.cursor(cursor_factory=psycopg2.extras.RealDictCursor),
                                                   new_po_id, delivery_entries, self.user_key)

                    if payments:
                        payments_values = [(
                            new_po_id, 
                            payment['payment_type'], 
                            payment['amount'], 
                            payment['payment_date'], 
                            payment['bank_name'], 
                            payment['bank_account_number'],
                            payment.get('bank_account_type', 'ออมทรัพย์') 
                        ) for payment in payments]
                        
                        psycopg2.extras.execute_values(
                            cursor, 
                            """INSERT INTO purchase_order_payments 
                               (purchase_order_id, payment_type, amount, payment_date, bank_name, bank_account_number, bank_account_type) 
                               VALUES %s""", 
                            payments_values
                        )

                    # [🔥 แก้ไข Indent ใหม่] ให้บังคับสถานะ Draft ได้ถูกต้อง
                    so_number_to_update = header.get("so_number")
                    so_warning = ""
                    if so_number_to_update:
                        # กฎใหม่: ไม่ดึงสถานะ SO ถอยหลังมั่ว (Paid ไม่แตะ / HR Verified กลับไปรอ HR ตรวจใหม่ + แจ้ง Director/HR)
                        so_status = sync_so_status_after_po_save(
                            cursor, so_number_to_update, header.get("po_number"), status == 'Draft',
                            self.user_key, detail=("แก้ไข PO เดิม" if self.editing_po_id else "เพิ่ม PO ใหม่"))
                        so_warning = sales_side_warning(so_number_to_update, so_status)
                    
                    if status == 'Pending Approval':
                        self._create_initial_approval_notification(cursor, new_po_id)
                
                conn.commit()
                
                try:
                    with conn.cursor() as cursor:
                        price_updates = [(item['unit_price'], item['weight_per_unit'], item['product_code']) for item in items if item.get('product_code') and item.get('unit_price') is not None]
                        if price_updates:
                            psycopg2.extras.execute_values(cursor, "UPDATE products SET last_unit_price = data.price, last_weight_per_unit = data.weight, last_updated = NOW() FROM (VALUES %s) AS data (price, weight, code) WHERE product_code = data.code", price_updates)
                            conn.commit()
                except Exception as update_err:
                    print(f"Could not update last price/weight: {update_err}")

                return {"success": True, "po_id": new_po_id, "status": status, "so_warning": so_warning}

            except Exception as e:
                if conn: conn.rollback()
                raise e
            finally:
                if conn: self.app_container.release_connection(conn)
    
        def on_success(result):
            self._po_saving = False
            hide_loading_message(loading_label)
            self._enable_buttons(save_buttons)
            messagebox.showinfo("สำเร็จ", f"บันทึก PO เป็น '{result['status']}' สำเร็จ", parent=self)
            if result.get("so_warning"):
                messagebox.showwarning("SO ไม่ได้อยู่ฝั่งจัดซื้อ", result["so_warning"], parent=self)
            try: self._load_product_master_data()
            except: pass

            if header.get('po_mode') == 'Multiple-PO':
                self._clear_form(keep_so=True, confirm=False)
            else:
                self._clear_form(keep_so=False, confirm=False)

        def on_error(error):
            self._po_saving = False
            hide_loading_message(loading_label)
            self._enable_buttons(save_buttons)
            messagebox.showerror("ข้อผิดพลาด", f"ไม่สามารถบันทึกได้: {str(error)}", parent=self)
            traceback.print_exc()
        
        self.async_helper.run_in_background(save_work, on_success, on_error)
        
    def _gather_delivery_entries(self):
        """ค่า B/C/สถานะซัพ ของแถว MT ในฟอร์ม → (รายการที่ต้องบันทึก, ข้อความผิดพลาด)"""
        entries = []
        for row in self.product_rows:
            code, name = row["code"].get().strip(), row["name"].get().strip()
            if row["status_var"].get() != "MT" or not name:
                continue
            try:
                values = row["delivery"].values()
            except ValueError as e:
                return [], f"{code or name}: {e}"
            entries.append({"item_key": po_delivery.item_key(code, name), "product_code": code, "product_name": name,
                            "values": values, "loaded": row["delivery"].loaded,
                            "loaded_key": row["delivery"].loaded_key, "reason": row["delivery"].reason()})
        return po_delivery.merge_form_rows(entries)

    def _load_delivery_into_rows(self, po_id):
        conn = self.app_container.get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor) as cursor:
                saved = po_delivery.load_saved(cursor, po_id)
        finally:
            conn.rollback()
            self.app_container.release_connection(conn)
        for row in self.product_rows:
            key = po_delivery.item_key(row["code"].get(), row["name"].get())
            if key in saved:
                row["delivery"].set_values(key, saved[key])

    def _find_save_buttons(self):
        save_buttons = []
        for child in self.winfo_children():
            self._find_buttons_recursive(child, save_buttons, ["บันทึก", "Save", "ขออนุมัติ"])
        return save_buttons

    def _find_buttons_recursive(self, widget, button_list, search_texts):
        try:
            if hasattr(widget, 'cget') and hasattr(widget, 'configure'):
                try:
                    text = widget.cget('text')
                    if text and any(search_text in text for search_text in search_texts):
                        button_list.append(widget)
                except: pass
            
            for child in widget.winfo_children():
                self._find_buttons_recursive(child, button_list, search_texts)
        except: pass

    def _disable_buttons(self, buttons):
        for button in buttons:
            try:
                if button.winfo_exists():
                    button.configure(state="disabled")
            except: pass

    def _enable_buttons(self, buttons):
        for button in buttons:
            try:
                if button.winfo_exists():
                    button.configure(state="normal")
            except: pass

    def _create_initial_approval_notification(self, cursor, po_id):
        try:
            cursor.execute("SELECT po_number, user_key FROM purchase_orders WHERE id = %s", (po_id,))
            po_info = cursor.fetchone()
            if not po_info: return
            po_number = po_info[0]

            cursor.execute("SELECT sale_key FROM sales_users WHERE role = 'Purchasing Manager' AND status = 'Active'")
            manager_keys = [row[0] for row in cursor.fetchall()]

            message = f"PO ใหม่ ({po_number}) รอการอนุมัติจากผู้จัดการ"

            for manager_key in manager_keys:
                cursor.execute(
                    "INSERT INTO notifications (user_key_to_notify, message, related_po_id, is_read) VALUES (%s, %s, %s, FALSE)",
                    (manager_key, message, po_id)
                )
        except Exception as e:
            print(f"Error creating initial PO approval notification: {e}")
            traceback.print_exc()

    def _load_po_to_edit(self, po_id):
        conn = self.app_container.get_connection()
        try:
            self._clear_form(confirm=False)
            self.editing_po_id = po_id
            
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                cursor.execute("SELECT * FROM purchase_orders WHERE id = %s", (po_id,))
                po_data = cursor.fetchone()
                if not po_data:
                    self.editing_po_id = None  # reset ให้ชัดเจน ป้องกัน FK error ตอน save
                    messagebox.showerror("Error", "ไม่พบ PO ที่ต้องการแก้ไข", parent=self)
                    return
                
                cursor.execute("SELECT * FROM purchase_order_items WHERE purchase_order_id = %s ORDER BY id", (po_id,))
                items_data = cursor.fetchall()
                
                cursor.execute("SELECT * FROM purchase_order_payments WHERE purchase_order_id = %s ORDER BY id", (po_id,))
                payments_data = cursor.fetchall()

            so_num = po_data.get("so_number", "")
            if so_num:
                values = self.so_entry.cget("values")
                matching_so_string = next((s for s in values if s.startswith(so_num)), None)
                if matching_so_string:
                    self.so_entry.set(matching_so_string)
                    self._on_so_selected(matching_so_string, is_editing=True)
                else:
                    self.so_entry.set(so_num)

            supplier_name_from_db = str(po_data.get("supplier_name") or "")
            self.supplier_name_combo.delete(0, 'end')
            self.supplier_name_combo.insert(0, supplier_name_from_db)
            
            supplier_dict_to_load = next((item for item in self.supplier_completion_data if item.get('name') == supplier_name_from_db), None)
            if supplier_dict_to_load:
                self._on_supplier_selected(supplier_dict_to_load)

            po_full_number = po_data.get("po_number", "PO")
            self.po_number_type_var.set(po_full_number[:2] if po_full_number[:2] in self.PO_PREFIXES else "PO")
            self.po_number_input_var.set(po_full_number)
            self.rr_number_var.set(po_data.get("rr_number", ""))
            utils.set_entry_text(self.department_entry, po_data.get("department", ""))
            utils.set_entry_text(self.pur_order_entry, po_data.get("pur_order", ""))
            self.po_mode_var.set(po_data.get("po_mode", "Single-PO")) 

            stock_cost_val = po_data.get('shipping_to_stock_cost', 0) or 0
            utils.set_entry_text(self.shipping_to_stock_cost_entry, f"{stock_cost_val:.2f}")
            self.shipping_to_stock_vat_var.set(po_data.get("shipping_to_stock_vat_type", "VAT"))
            self.shipping_to_stock_wht_var.set(po_data.get("shipping_to_stock_wht_type", "ไม่มีหัก"))
            self.shipping_to_stock_date_selector.set_date(po_data.get("shipping_to_stock_date"))
            self.shipping_to_stock_type_var.set(po_data.get("shipping_to_stock_shipper", "ซัพพลายเออร์จัดส่ง"))
            utils.set_entry_text(self.shipping_to_stock_driver_entry, po_data.get("shipping_to_stock_driver", ""))
            utils.set_entry_text(self.shipping_to_stock_plate_entry, po_data.get("shipping_to_stock_plate", ""))
            utils.set_entry_text(self.shipping_to_stock_notes_entry, po_data.get("shipping_to_stock_notes", ""))

            site_cost_val = po_data.get('shipping_to_site_cost', 0) or 0
            utils.set_entry_text(self.shipping_to_site_cost_entry, f"{site_cost_val:.2f}")
            self.shipping_to_site_vat_var.set(po_data.get("shipping_to_site_vat_type", "VAT"))
            self.shipping_to_site_wht_var.set(po_data.get("shipping_to_site_wht_type", "ไม่มีหัก"))
            self.shipping_to_site_date_selector.set_date(po_data.get("shipping_to_site_date"))
            self.shipping_to_site_type_var.set(po_data.get("shipping_to_site_shipper", "ซัพพลายเออร์จัดส่ง"))
            utils.set_entry_text(self.shipping_to_site_driver_entry, po_data.get("shipping_to_site_driver", ""))
            utils.set_entry_text(self.shipping_to_site_plate_entry, po_data.get("shipping_to_site_plate", ""))
            utils.set_entry_text(self.shipping_to_site_notes_entry, po_data.get("shipping_to_site_notes", ""))

            if so_num: self.sync_transport_cost_to_po(so_num)

            utils.set_entry_text(self.cutting_cost_entry, f"{po_data.get('cutting_cost', 0):.2f}")
            self.cutting_vat_var.set(po_data.get("cutting_vat_type", "VAT"))
            self.cutting_wht_var.set(po_data.get("cutting_wht_type", "No"))
            utils.set_entry_text(self.cutting_remark_entry, po_data.get("cutting_remark", ""))

            for row in self.product_rows:
                for widget in row["widgets"]: widget.destroy()
            self.product_rows.clear()
            
            if not items_data:
                self._add_product_row()
            else:
                for item in items_data:
                    self._add_product_row()
                    last_row = self.product_rows[-1]
                    last_row["name_var"].set(str(item.get("product_name") or ""))
                    last_row["status_var"].set(str(item.get("status") or "Stock"))
                    last_row["code"].insert(0, str(item.get("product_code") or ""))
                    last_row["warehouse_var"].set(str(item.get("warehouse") or ""))
                    last_row["qty"].insert(0, f"{(item.get('quantity') or 0):.2f}")
                    last_row["weight"].insert(0, f"{(item.get('weight_per_unit') or 0):.2f}")
                    last_row["price"].insert(0, f"{(item.get('unit_price') or 0):.3f}")
                    last_row["discount_entry"].insert(0, f"{(item.get('discount_value') or 0):.2f}")
                    last_row["discount_type_var"].set(str(item.get("discount_type") or "บาท"))
                self._load_delivery_into_rows(po_id)
            
            if po_data.get("vat_7_percent_checked"): self.vat_checkbox.select()
            else: self.vat_checkbox.deselect()
            if po_data.get("wht_3_percent_checked"): self.vat3_checkbox.select()
            else: self.vat3_checkbox.deselect()

            utils.set_entry_text(self.end_of_bill_discount_entry, f"{po_data.get('bill_discount', 0):.2f}")

            for p_data in payments_data:
                p_type = p_data.get('payment_type')
                if p_type in self.payment_entries:
                    p_widgets = self.payment_entries[p_type]
                    
                    utils.set_entry_text(p_widgets["amount"], f"{p_data.get('amount', 0):,.2f}")
                    
                    if p_widgets.get("date"): 
                        p_widgets["date"].set_date(p_data.get("payment_date"))
                    
                    if p_widgets.get("bank_menu"): 
                        p_widgets["bank_menu"].set(p_data.get("bank_name", "ระบุเอง"))
                    
                    if p_widgets.get("account_entry"): 
                        utils.set_entry_text(p_widgets["account_entry"], p_data.get("bank_account_number", ""))
                    
                    if p_widgets.get("acc_type_var"):
                        acc_type = p_data.get("bank_account_type")
                        if acc_type and acc_type in ["ออมทรัพย์", "กระแสรายวัน"]:
                            p_widgets["acc_type_var"].set(acc_type)
                        else:
                            p_widgets["acc_type_var"].set("ออมทรัพย์") 
            
            self._update_summary()

        except Exception as e:
            messagebox.showerror("Error", f"เกิดข้อผิดพลาดในการโหลดข้อมูล: {e}\n{traceback.format_exc()}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)
    
    def _clear_form(self, confirm=True, keep_so=False):
        if confirm and not messagebox.askyesno("ยืนยัน", "คุณต้องการล้างข้อมูลทั้งหมดในฟอร์มใช่หรือไม่?", parent=self):
            return
        
        if not keep_so:
            self.so_entry.set("")
            self.current_commission_data = None
            if self.sales_data_popup and self.sales_data_popup.winfo_exists():
                self.sales_data_popup.destroy()
                self.sales_data_popup = None

        self.editing_po_id = None
        if hasattr(self, 'po_core_warning_label') and self.po_core_warning_label.winfo_exists():
            self.po_core_warning_label.configure(text="")
        self.shipping_to_stock_vat_var.set("VAT")
        self.shipping_to_site_vat_var.set("VAT")
        self.shipping_to_stock_wht_var.set("ไม่มีหัก")
        self.shipping_to_site_wht_var.set("ไม่มีหัก")
        
        self.cutting_vat_var.set("VAT")
        self.cutting_wht_var.set("No")
        
        self.department_entry.delete(0, 'end')
        self.pur_order_entry.delete(0, 'end')
        self.po_number_type_var.set("PO")
        self.po_number_input_var.set("")
        self.rr_number_var.set("RR")
        self._validate_po_input()

        self.supplier_name_combo.delete(0, 'end')
        self.supplier_code_entry.delete(0, 'end')
        self.credit_term_entry.delete(0, 'end')
        
        for row in self.product_rows:
            for widget in row["widgets"]:
                widget.destroy()
        self.product_rows.clear()
        self._add_product_row()
        
        entries_to_clear = [
            self.shipping_to_stock_cost_entry, self.shipping_to_stock_notes_entry,
            self.shipping_to_stock_driver_entry, self.shipping_to_stock_plate_entry,
            self.shipping_to_site_cost_entry, self.shipping_to_site_notes_entry,
            self.shipping_to_site_driver_entry, self.shipping_to_site_plate_entry,   
            self.cutting_cost_entry, self.cutting_remark_entry,
            self.total_weight_summary_entry, self.total_cost_entry,
            self.end_of_bill_discount_entry,
            self.vat3_entry, self.vat7_entry, self.grand_total_with_vat_entry, self.grand_total_payable_entry
        ]
        
        for entry in entries_to_clear:
            if hasattr(entry, 'winfo_exists') and entry.winfo_exists():
                is_readonly = entry.cget("state") == "readonly"
                if is_readonly: entry.configure(state="normal")
                entry.delete(0, "end")
                if is_readonly: entry.configure(state="readonly")
        
        for p_type in ["Payment 1", "Payment 2", "Full Payment", "CN Refund"]:
            p_dict = self.payment_entries.get(p_type)
            if p_dict:
                if p_dict.get("amount") and p_dict["amount"].winfo_exists():
                    p_dict['amount'].delete(0, "end")
                if p_dict.get("date") and p_dict["date"].winfo_exists():
                    p_dict["date"].set_date(None)
                if p_dict.get("percent_var"):
                    p_dict["percent_var"].set("ระบุยอดเอง")
                if p_dict.get("account_entry") and p_dict["account_entry"].winfo_exists():
                    p_dict["account_entry"].delete(0, "end")
                if p_dict.get("bank_menu") and p_dict["bank_menu"].winfo_exists():
                    p_dict["bank_menu"].set(self.bank_list[0])
            
        self.total_deposit_var.set("0.00")
        self.balance_due_var.set("0.00")

        if hasattr(self, 'vat3_checkbox'): self.vat3_checkbox.deselect()
        if hasattr(self, 'vat_checkbox'): self.vat_checkbox.select()   # default = VAT ติ๊กอยู่เสมอ
            
        self._update_summary()

    def _calculate_payment_from_percentage(self, selected_value, percent_var, amount_entry):
        try:
            if selected_value == "ระบุยอดเอง":
                return

            grand_total = utils.convert_to_float(self.grand_total_payable_entry.get())
            if grand_total <= 0:
                amount_entry.delete(0, tk.END)
                self._update_summary()
                return

            percent = float(selected_value.replace('%', '')) / 100.0
            calculated_amount = grand_total * percent
            
            amount_entry.delete(0, tk.END)
            amount_entry.insert(0, f"{calculated_amount:,.2f}")
            self._update_summary()

        except (ValueError, TypeError) as e:
            print(f"Error calculating payment from percentage: {e}")
            self._update_summary()

# =============================================================================
#  SLA DASHBOARD — แท็บ SLA สำหรับ Manager Purchase
# =============================================================================
class SLADashboard(CTkFrame):
    """แสดง SLA ของจัดซื้อ — เวลาตั้งแต่พิมพ์ SO จนถึงกด Copy Short Note"""

    COLS = [
        ("Sale order",       223),
        ("Order No.",        116),
        ("Sale",              72),
        ("PU",                88),
        ("Win %",              72),
        ("Temp",              68),
        ("เวลาเริ่มทำ",       104),
        ("เวลาส่งราคา",       114),
        ("ใช้เวลา",            79),
        ("ประเภท",             125),
        ("Target",             72),
        ("Extend",             75),
        ("ผลต่าง",             80),
        ("ผล SLA",            116),
        ("สถานะ W/L",          198),
        ("Sum of ราคาขาย",    260),
    ]
    # SLA target (นาที) แยกตาม Normal vs 100K+ / >5 SKU
    SLA_TARGET_NORMAL = {"HOT": 30,  "WARM": 60,  "COLD": 120}
    SLA_TARGET_LARGE  = {"HOT": 60,  "WARM": 90,  "COLD": 150}
    SLA_MADE_TO_ORDER_ADD = 1440  # +1 วัน (24 ชม.) สำหรับ สั่งผลิต
    TEMP_COLOR = {"HOT": "#FEE2E2", "WARM": "#FEF9C3", "COLD": "#DBEAFE"}

    def __init__(self, master, app_container):
        super().__init__(master, fg_color="transparent")
        self.app = app_container
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        self.grid_rowconfigure(3, weight=0)

        # ── row 0: Title ──────────────────────────────────────────────────────
        CTkLabel(self, text="⏱  SLA จัดซื้อ — ระยะเวลาเสนอราคา",
                 font=CTkFont(size=15, weight="bold")).grid(
            row=0, column=0, sticky="w", padx=16, pady=(12, 4))

        # ── row 1: Filter bar ─────────────────────────────────────────────────
        fbar = CTkFrame(self, fg_color="#F1F5F9", corner_radius=8,
                        border_width=1, border_color="#E2E8F0")
        fbar.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 6))

        CTkLabel(fbar, text="ตั้งแต่:", font=CTkFont(size=12)).pack(
            side="left", padx=(12, 4), pady=8)
        self._date_from_var = tk.StringVar(value="")
        _DE_KW = dict(
            background="#1D4ED8", foreground="white", borderwidth=0,
            headersbackground="#1D4ED8", headersforeground="white",
            selectbackground="#2563EB", selectforeground="white",
            normalbackground="#FFFFFF", normalforeground="#111827",
            weekendbackground="#FFFFFF", weekendforeground="#991B1B",
            othermonthforeground="#9CA3AF", othermonthbackground="#FFFFFF",
            othermonthweforeground="#9CA3AF", othermonthwebackground="#FFFFFF",
            font=("Tahoma", 14),
            date_pattern="dd/mm/yyyy", locale="th_TH",
            showweeknumbers=False, showothermonthdays=False,
            year=datetime.now().year,
        )
        if _HAS_CAL:
            self._cal_from = _PatchedDE(fbar, width=11, textvariable=self._date_from_var, **_DE_KW)
            self._cal_from.delete(0, "end")
            self._cal_from.pack(side="left", pady=8, padx=(0, 8))
            self._cal_from.bind("<<DateEntrySelected>>", lambda e: self._load())
        else:
            CTkEntry(fbar, textvariable=self._date_from_var, width=100,
                     placeholder_text="dd/mm/yyyy").pack(side="left", pady=8, padx=(0, 8))

        CTkLabel(fbar, text="ถึง:", font=CTkFont(size=12)).pack(
            side="left", padx=(0, 4), pady=8)
        self._date_to_var = tk.StringVar(value="")
        if _HAS_CAL:
            self._cal_to = _PatchedDE(fbar, width=11, textvariable=self._date_to_var, **_DE_KW)
            self._cal_to.delete(0, "end")
            self._cal_to.pack(side="left", pady=8, padx=(0, 16))
            self._cal_to.bind("<<DateEntrySelected>>", lambda e: self._load())
        else:
            CTkEntry(fbar, textvariable=self._date_to_var, width=100,
                     placeholder_text="dd/mm/yyyy").pack(side="left", pady=8, padx=(0, 16))

        CTkLabel(fbar, text="ยอด:", font=CTkFont(size=12)).pack(
            side="left", padx=(0, 4), pady=8)
        self._sale_min_var = tk.StringVar(value="")
        CTkEntry(fbar, textvariable=self._sale_min_var, width=90,
                 placeholder_text="0").pack(side="left", pady=8, padx=(0, 4))
        CTkLabel(fbar, text="ถึง", font=CTkFont(size=12)).pack(side="left", padx=(0, 4))
        self._sale_max_var = tk.StringVar(value="")
        CTkEntry(fbar, textvariable=self._sale_max_var, width=90,
                 placeholder_text="ไม่จำกัด").pack(side="left", pady=8, padx=(0, 8))
        CTkButton(fbar, text="ค้นหา", width=70, height=28, font=CTkFont(size=12),
                  command=self._load).pack(side="left", pady=8, padx=(0, 16))

        CTkLabel(fbar, text="PU:", font=CTkFont(size=12)).pack(
            side="left", padx=(0, 4), pady=8)
        self._user_var = tk.StringVar(value="ทั้งหมด")
        self._user_cb = CTkComboBox(fbar, variable=self._user_var, width=130,
                                    values=["ทั้งหมด"], font=CTkFont(size=12),
                                    command=lambda _: self._load())
        self._user_cb.pack(side="left", pady=8, padx=(0, 16))

        CTkLabel(fbar, text="Sale:", font=CTkFont(size=12)).pack(
            side="left", padx=(0, 4), pady=8)
        self._sale_var = tk.StringVar(value="ทั้งหมด")
        self._sale_cb = CTkComboBox(fbar, variable=self._sale_var, width=130,
                                    values=["ทั้งหมด"], font=CTkFont(size=12),
                                    command=lambda _: self._load())
        self._sale_cb.pack(side="left", pady=8, padx=(0, 16))

        CTkLabel(fbar, text="Temp:", font=CTkFont(size=12)).pack(
            side="left", padx=(0, 4), pady=8)
        self._temp_var = tk.StringVar(value="ทั้งหมด")
        self._temp_cb = CTkComboBox(fbar, variable=self._temp_var, width=150,
                                    values=["ทั้งหมด"] + self._TEMP_OPTIONS,
                                    font=CTkFont(size=12),
                                    command=lambda _: self._load())
        self._temp_cb.pack(side="left", pady=8, padx=(0, 16))

        CTkButton(fbar, text="🔄 รีเฟรช", width=90, height=30,
                  font=CTkFont(size=12),
                  command=self._refresh_all).pack(side="right", padx=12, pady=8)
        CTkButton(fbar, text="📥 Export Excel", width=110, height=30,
                  font=CTkFont(size=12), fg_color="#16A34A", hover_color="#15803D",
                  command=self._export_excel).pack(side="right", padx=(0, 4), pady=8)
        CTkButton(fbar, text="📅 วันหยุด", width=90, height=30,
                  font=CTkFont(size=12), fg_color="#7C3AED", hover_color="#6D28D9",
                  command=self._show_holidays).pack(side="right", padx=(0, 4), pady=8)
        CTkButton(fbar, text="📌 วันนี้", width=85, height=30,
                  font=CTkFont(size=12), fg_color="#0EA5E9", hover_color="#0284C7",
                  command=self._filter_today).pack(side="right", padx=(0, 4), pady=8)
        CTkButton(fbar, text="⏳ งานค้าง", width=95, height=30,
                  font=CTkFont(size=12), fg_color="#D97706", hover_color="#B45309",
                  command=self._show_pending_popup).pack(side="right", padx=(0, 4), pady=8)

        # ── row 2: Treeview ───────────────────────────────────────────────────
        frame = CTkFrame(self, fg_color="white", corner_radius=10,
                         border_width=1, border_color="#E2E8F0")
        frame.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 4))
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)

        col_ids = [c[0] for c in self.COLS]
        self.tree = ttk.Treeview(frame, columns=col_ids, show="headings",
                                 selectmode="browse")
        for label, w in self.COLS:
            self.tree.heading(label, text=label)
            anchor  = "w" if label == "Sale order" else "center"
            stretch = tk.NO
            self.tree.column(label, width=w, minwidth=40,
                             anchor=anchor, stretch=stretch)

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        def _vsb_set(*args):
            vsb.set(*args)
            self.after_idle(self._paint_status_cells)
        self.tree.configure(yscrollcommand=_vsb_set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<Configure>", lambda e: self.after_idle(self._paint_status_cells))
        self.tree.bind("<ButtonRelease-1>", lambda e: self.after(50, self._paint_status_cells))
        self._status_cell_labels = []

        style = ttk.Style()
        style.configure("Treeview",         font=("Tahoma", 11), rowheight=30)
        style.configure("Treeview.Heading", font=("Tahoma", 11, "bold"))
        # 4-level SLA result tags (row background + text color)
        self.tree.tag_configure("fast",    background="#DCFCE7", foreground="#166534")  # รวดเร็ว   — เขียว
        self.tree.tag_configure("medium",  background="#FEF9C3", foreground="#854D0E")  # ปานกลาง  — เหลือง
        self.tree.tag_configure("slow",    background="#FECACA", foreground="#991B1B")  # ช้า        — แดง
        self.tree.tag_configure("pending", background="#E2E8F0", foreground="#374151")  # ดำเนินการ — เทา
        self.tree.tag_configure("unrated", background="#F1F5F9", foreground="#64748B")  # ประเมินไม่ได้ — เทาอ่อน

        # ── row 3: Summary bar ────────────────────────────────────────────────
        sbar = CTkFrame(self, fg_color="#F1F5F9", corner_radius=8,
                        border_width=1, border_color="#E2E8F0")
        sbar.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 12))
        self._summary_label = CTkLabel(sbar, text="", font=CTkFont(size=12),
                                       text_color="#374151")
        self._summary_label.pack(side="left", padx=16, pady=6)

        sales_chip = CTkFrame(sbar, fg_color="#DCFCE7", corner_radius=6)
        sales_chip.pack(side="left", padx=(0, 16), pady=6)
        self._summary_sales_label = CTkLabel(
            sales_chip, text="💰 Sum of ราคาขาย: ฿0.00",
            font=CTkFont(size=14, weight="bold"), text_color="#166534")
        self._summary_sales_label.pack(padx=12, pady=4)

        # ── Legend สี SLA — โชว์ % ของแต่ละสถานะจากยอด order ทั้งหมดที่แสดงอยู่ ─────────
        # (เดิมโชว์เกณฑ์ % ของ Target ที่ใช้ตัดสี เปลี่ยนเป็นโชว์สัดส่วนจริงของแต่ละสีแทน
        #  ตามที่ PM อยากเห็นว่าตอนนี้เขียว/เหลือง/แดง/เทา กี่ % ของงานทั้งหมด)
        legend_items = [
            ("fast",    "[ รวดเร็ว ]",   "#DCFCE7", "#166534"),
            ("medium",  "[ ปานกลาง ]",  "#FEF9C3", "#854D0E"),
            ("slow",    "[ ช้า ]",        "#FECACA", "#991B1B"),
            ("pending", "[ ดำเนินการ ]", "#E2E8F0", "#374151"),
            # 🟢 [เพิ่มใหม่] แถวที่ไม่มีประเภท/Target ให้ตัดสิน — เดิมถูกนับเป็น "รวดเร็ว" อัตโนมัติ
            # (บัคที่ทำให้ % รวดเร็วสูงเกินจริง) แยกเป็นสถานะของตัวเอง ไม่นับปนกับ 3 สถานะที่ประเมินได้จริง
            ("unrated", "[ ประเมินไม่ได้ ]", "#F1F5F9", "#64748B"),
        ]
        self._legend_labels = {}
        for tag, label, bg, fg in legend_items:
            chip = CTkFrame(sbar, fg_color=bg, corner_radius=6)
            chip.pack(side="left", padx=(4, 0), pady=5)
            lbl = CTkLabel(chip, text=f"{label}  0%",
                           font=CTkFont(size=11), text_color=fg,
                           fg_color=bg)
            lbl.pack(padx=8, pady=3)
            self._legend_labels[tag] = (lbl, label)

        self._products_map = {}   # iid → full product text
        self._memo_map      = {}   # iid → sale memo text (ไม่โชว์เป็นคอลัมในตาราง แก้ใน popup เท่านั้น)
        self._extend_map   = {}   # iid → {"so_number", "extend_no", "extend_id", "status"}

        # ── Double click → popup รายการสินค้า ──────────────────────────────
        def _on_double_click(event):
            import tkinter as tk
            import tkinter.ttk as ttk2
            iid = self.tree.identify_row(event.y)
            if not iid:
                return
            products_raw = self._products_map.get(iid, "")
            if not products_raw:
                return

            items = []
            for entry in products_raw.split(";;"):
                parts = entry.split("|")
                cb_id = parts[0].strip() if len(parts) > 0 else ""
                name  = parts[1].strip() if len(parts) > 1 else ""
                qty   = parts[2].strip() if len(parts) > 2 else "-"
                price = parts[3].strip() if len(parts) > 3 else "-"
                if name:
                    items.append((cb_id, name, qty, price))

            vals      = self.tree.item(iid, "values")
            col_names = [c[0] for c in self.COLS]
            so_val    = vals[0] if vals else ""
            sales_val = vals[-1] if vals else ""
            pu_val    = vals[col_names.index("PU")] if "PU" in col_names and vals else ""
            temp_val  = vals[col_names.index("Temp")] if "Temp" in col_names and vals else "-"
            TEMP_COLOR_MAP = {"HOT": "#EF4444", "WARM": "#F59E0B", "COLD": "#3B82F6"}

            def _temp_bg(t):
                base = str(t).strip().upper().split("-")[0]
                return TEMP_COLOR_MAP.get(base, "#6B7280")

            pop = tk.Toplevel(self)
            pop.title("รายการสินค้า")
            pop.resizable(True, True)
            pop.grab_set()
            self._center_popup(pop, 620, min(len(items), 14) * 28 + 120)

            # Header
            hdr = tk.Frame(pop, bg="#1E3A5F")
            hdr.pack(fill="x")
            tk.Label(hdr, text=f"SO: {so_val}", font=("Tahoma", 12, "bold"),
                     fg="white", bg="#1E3A5F").pack(side="left", padx=14, pady=10)
            total_lbl = tk.Label(hdr, text=f"ยอดรวม: {sales_val}", font=("Tahoma", 11),
                                  fg="#93C5FD", bg="#1E3A5F")
            total_lbl.pack(side="right", padx=14, pady=10)

            # Temp — แก้ไขได้ตรงนี้ (เขียนกลับไปที่ sla_benchmark + cost_benchmarks.PRIORITY)
            temp_row = tk.Frame(pop, bg="white")
            temp_row.pack(fill="x", padx=14, pady=(10, 0))
            tk.Label(temp_row, text="Temp", font=("Tahoma", 10),
                     fg="#6B7280", bg="white", width=10, anchor="w").pack(side="left")

            temp_lbl = tk.Label(temp_row, text=f"  {str(temp_val).strip() or 'ยังไม่ระบุ'}  ",
                                 font=("Tahoma", 10, "bold"), fg="white", bg=_temp_bg(temp_val),
                                 padx=6, pady=3)
            temp_lbl.pack(side="left", padx=(10, 0))

            def _on_temp_picked(opt, so=so_val, pu=pu_val, lbl=temp_lbl):
                self._update_so_temp(so, pu, opt)
                lbl.configure(text=f"  {opt}  ", bg=_temp_bg(opt))

            def _open_temp_menu():
                menu = tk.Menu(pop, tearoff=0, font=("Tahoma", 10))
                for opt in self._TEMP_OPTIONS:
                    menu.add_command(label=opt, command=lambda o=opt: _on_temp_picked(o))
                x = temp_edit_btn.winfo_rootx()
                y = temp_edit_btn.winfo_rooty() + temp_edit_btn.winfo_height() + 2
                try:
                    menu.tk_popup(x, y)
                finally:
                    menu.grab_release()

            temp_edit_btn = tk.Button(temp_row, text="✎  แก้ไข Temp", font=("Tahoma", 10, "bold"),
                                       fg="white", bg="#1D4ED8", activebackground="#1E40AF",
                                       activeforeground="white", relief="flat", bd=0,
                                       padx=14, pady=5, cursor="hand2",
                                       command=_open_temp_menu)
            temp_edit_btn.pack(side="right")
            temp_edit_btn.bind("<Enter>", lambda e: temp_edit_btn.configure(bg="#1E40AF"))
            temp_edit_btn.bind("<Leave>", lambda e: temp_edit_btn.configure(bg="#1D4ED8"))

            # สถานะ W/L — แก้ไขได้ตรงนี้ (เขียนกลับไปที่ cost_benchmarks โดยตรง
            # มีผลกับตารางเทียบราคาและ Dashboard เทียบราคาด้วย ไม่ใช่แค่หน้า SLA)
            status_val = (vals[col_names.index("สถานะ W/L")]
                          if "สถานะ W/L" in col_names and vals else "-")

            def _status_colors(raw):
                raw = str(raw).strip()
                code = raw.split()[0] if raw and raw != "-" else None
                return self._STATUS_CELL_COLORS.get(code, ("#E5E7EB", "#374151"))

            status_row = tk.Frame(pop, bg="white")
            status_row.pack(fill="x", padx=14, pady=(6, 4))
            tk.Label(status_row, text="สถานะ W/L", font=("Tahoma", 10),
                     fg="#6B7280", bg="white", width=10, anchor="w").pack(side="left")

            badge_bg, badge_fg = _status_colors(status_val)
            status_lbl = tk.Label(status_row, text=f"  {str(status_val).strip() or '-'}  ",
                                   font=("Tahoma", 10, "bold"), fg=badge_fg, bg=badge_bg,
                                   padx=6, pady=3)
            status_lbl.pack(side="left", padx=(10, 0))

            def _on_status_picked(opt, so=so_val, lbl=status_lbl):
                self._update_so_status(so, opt)
                bg, fg = _status_colors(opt)
                lbl.configure(text=f"  {opt}  ", bg=bg, fg=fg)

            def _open_edit_menu():
                menu = tk.Menu(pop, tearoff=0, font=("Tahoma", 10))
                for opt in self._STATUS_OPTIONS:
                    menu.add_command(label=opt, command=lambda o=opt: _on_status_picked(o))
                x = edit_btn.winfo_rootx()
                y = edit_btn.winfo_rooty() + edit_btn.winfo_height() + 2
                try:
                    menu.tk_popup(x, y)
                finally:
                    menu.grab_release()

            edit_btn = tk.Button(status_row, text="✎  แก้ไขสถานะ", font=("Tahoma", 10, "bold"),
                                  fg="white", bg="#1D4ED8", activebackground="#1E40AF",
                                  activeforeground="white", relief="flat", bd=0,
                                  padx=14, pady=5, cursor="hand2",
                                  command=_open_edit_menu)
            edit_btn.pack(side="right")
            edit_btn.bind("<Enter>", lambda e: edit_btn.configure(bg="#1E40AF"))
            edit_btn.bind("<Leave>", lambda e: edit_btn.configure(bg="#1D4ED8"))

            tk.Frame(pop, bg="#E5E7EB", height=1).pack(fill="x")

            # Sale Memo — พิมพ์บันทึกอิสระผูกกับ SO นี้ (เก็บใน sla_memo, 1 SO = 1 memo ล่าสุด)
            memo_val = self._memo_map.get(iid, "")
            memo_row = tk.Frame(pop, bg="white")
            memo_row.pack(fill="x", padx=14, pady=(6, 4))
            tk.Label(memo_row, text="Sale Memo", font=("Tahoma", 10),
                     fg="#6B7280", bg="white", width=10, anchor="w").pack(side="left", anchor="n")

            memo_entry = tk.Text(memo_row, font=("Tahoma", 10), height=3, width=40,
                                  wrap="word", relief="solid", borderwidth=1)
            memo_entry.pack(side="left", padx=(10, 8), fill="x", expand=True)
            memo_entry.insert("1.0", str(memo_val).strip() if memo_val and str(memo_val).strip() != "-" else "")

            def _save_memo(so=so_val, entry=memo_entry):
                text = entry.get("1.0", "end").strip()
                self._update_so_memo(so, text)

            memo_btn = tk.Button(memo_row, text="💾 บันทึก", font=("Tahoma", 10, "bold"),
                                  fg="white", bg="#1D4ED8", activebackground="#1E40AF",
                                  activeforeground="white", relief="flat", bd=0,
                                  padx=14, pady=5, cursor="hand2",
                                  command=_save_memo)
            memo_btn.pack(side="left", anchor="n")
            memo_btn.bind("<Enter>", lambda e: memo_btn.configure(bg="#1E40AF"))
            memo_btn.bind("<Leave>", lambda e: memo_btn.configure(bg="#1D4ED8"))

            tk.Frame(pop, bg="#E5E7EB", height=1).pack(fill="x")

            # Table frame
            tbl_frame = tk.Frame(pop, bg="white")
            tbl_frame.pack(fill="both", expand=True, padx=12, pady=(8, 0))

            cols = ("รายการสินค้า", "จำนวน", "ราคา/เส้น", "Select")
            tree2 = ttk2.Treeview(tbl_frame, columns=cols, show="headings",
                                  height=min(len(items), 12))
            tree2.heading("รายการสินค้า", text="รายการสินค้า", anchor="w")
            tree2.heading("จำนวน",        text="จำนวน",        anchor="center")
            tree2.heading("ราคา/เส้น",    text="ราคา/เส้น",    anchor="center")
            tree2.heading("Select",       text="Select ✎",     anchor="center")
            tree2.column("รายการสินค้า", width=340, anchor="w")
            tree2.column("จำนวน",        width=80,  anchor="center")
            tree2.column("ราคา/เส้น",    width=100, anchor="center")
            tree2.column("Select",       width=90,  anchor="center")

            style2 = ttk2.Style()
            style2.configure("Popup.Treeview", font=("Tahoma", 11), rowheight=26)
            style2.configure("Popup.Treeview.Heading", font=("Tahoma", 11, "bold"))
            tree2.configure(style="Popup.Treeview")

            row_cb_ids = {}
            for i, (cb_id, name, qty, price) in enumerate(items):
                row_iid = tree2.insert("", "end", values=(name, qty, price, "✔"),
                                        tags=("odd" if i % 2 == 0 else "even",))
                row_cb_ids[row_iid] = cb_id
            tree2.tag_configure("odd",  background="#F8FAFC")
            tree2.tag_configure("even", background="#FFFFFF")

            def _on_tree2_click(event):
                row_iid = tree2.identify_row(event.y)
                col_id  = tree2.identify_column(event.x)
                if not row_iid or col_id != "#4":  # #4 = Select column
                    return
                cb_id = row_cb_ids.get(row_iid)
                if not cb_id:
                    return
                menu = tk.Menu(pop, tearoff=0, font=("Tahoma", 10))
                for opt in self._ROW_SELECT_QUICK_OPTIONS:
                    menu.add_command(
                        label=opt,
                        command=lambda o=opt, ri=row_iid, cid=cb_id: _on_select_picked(cid, o, ri))
                try:
                    menu.tk_popup(event.x_root, event.y_root)
                finally:
                    menu.grab_release()

            def _on_select_picked(cb_id, new_select, row_iid):
                new_total = self._update_row_select(cb_id, new_select, so_number=so_val)
                if new_select == "✔":
                    tree2.set(row_iid, "Select", "✔")
                else:
                    # ไม่ใช่ ✔ แล้ว = เอาออกจากรายการที่นับใน popup/Sum นี้
                    tree2.delete(row_iid)
                    row_cb_ids.pop(row_iid, None)
                    remaining = len(tree2.get_children())
                    count_lbl.configure(text=f"รายการทั้งหมด {remaining} รายการ")
                if new_total is not None:
                    total_lbl.configure(text=f"ยอดรวม: ฿{new_total:,.2f}" if new_total else "ยอดรวม: -")

            tree2.bind("<Button-1>", _on_tree2_click)

            sb2 = ttk2.Scrollbar(tbl_frame, orient="vertical", command=tree2.yview)
            tree2.configure(yscrollcommand=sb2.set)
            sb2.pack(side="right", fill="y")
            tree2.pack(side="left", fill="both", expand=True)

            # Footer
            foot = tk.Frame(pop, bg="white")
            foot.pack(fill="x", padx=12, pady=8)
            count_lbl = tk.Label(foot, text=f"รายการทั้งหมด {len(items)} รายการ",
                                  font=("Tahoma", 10), fg="#6B7280", bg="white")
            count_lbl.pack(side="left")
            tk.Button(foot, text="ปิด", command=pop.destroy, font=("Tahoma", 11),
                      bg="#E5E7EB", relief="flat", padx=20, pady=4).pack(side="right")

            pop.update_idletasks()
            w, h = pop.winfo_reqwidth() + 20, pop.winfo_reqheight() + 20
            px = self.winfo_rootx() + (self.winfo_width()  - w) // 2
            py = self.winfo_rooty() + (self.winfo_height() - h) // 2
            pop.geometry(f"{w}x{h}+{px}+{py}")

        self.tree.bind("<Double-1>", _on_double_click)
        self._on_double_click = _on_double_click
        self._refresh_all()

    def _refresh_all(self):
        """โหลด filter options ใหม่ แล้วโหลดข้อมูล"""
        conn = None
        try:
            conn = self.app.get_connection()
            df_all = pd.read_sql_query(
                "SELECT user_key, started_at FROM sla_benchmark ORDER BY started_at DESC",
                conn)
            # PU user — รวมจาก sla_benchmark + cost_benchmarks.created_by
            pu_set = set(df_all["user_key"].dropna().unique().tolist()) if not df_all.empty else set()
            try:
                cb_pu_df = pd.read_sql_query(
                    """SELECT DISTINCT created_by FROM cost_benchmarks
                       WHERE created_by IS NOT NULL AND created_by != ''""",
                    conn)
                pu_set |= set(cb_pu_df["created_by"].dropna().unique().tolist())
            except Exception as _e:
                print(f"SLA cb PU filter error: {_e}")
            users = ["ทั้งหมด"] + sorted(pu_set)
            self._user_cb.configure(values=users)

            # Sale keys จาก cost_benchmarks ตาม SO ที่มีใน sla_benchmark
            try:
                sales_df = pd.read_sql_query("""
                    SELECT DISTINCT cb."รหัส Sale" AS sale_key
                    FROM cost_benchmarks cb
                    JOIN sla_benchmark s ON cb."Sale Order No." = s.so_number
                    WHERE cb."Select" IN ('✔', 'เทียบ ✔', 'เทียบเพื่อชุบ ✔')
                      AND cb."รหัส Sale" IS NOT NULL
                      AND cb."รหัส Sale" <> ''
                    ORDER BY cb."รหัส Sale"
                """, conn)
                sale_opts = ["ทั้งหมด"] + sales_df["sale_key"].dropna().tolist()
            except Exception as _e:
                print(f"SLA sale filter error: {_e}")
                sale_opts = ["ทั้งหมด"]
            self._sale_cb.configure(values=sale_opts)

        except Exception as e:
            print(f"SLA refresh_all error: {e}")
        finally:
            if conn:
                self.app.release_connection(conn)
        self._load()

    def _center_popup(self, pop, w, h):
        """จัด popup ให้อยู่กลางหน้าต่างหลัก"""
        self.update_idletasks()
        root = self.winfo_toplevel()
        rx = root.winfo_x() + (root.winfo_width()  - w) // 2
        ry = root.winfo_y() + (root.winfo_height() - h) // 2
        pop.geometry(f"{w}x{h}+{rx}+{ry}")

    def _filter_today(self):
        """Set filter date range เป็นวันนี้"""
        from datetime import date as _date
        today = _date.today()
        today_str = today.strftime("%d/%m/%Y")
        self._date_from_var.set(today_str)
        self._date_to_var.set(today_str)
        if _HAS_CAL:
            self._cal_from.set_date(today)
            self._cal_to.set_date(today)
        self._load()

    def _load(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        self._products_map.clear()
        self._extend_map.clear()
        self._export_rows = []   # เก็บ rows สำหรับ Export Excel
        try:
            user_sel  = self._user_var.get()
            sale_sel  = self._sale_var.get()
            temp_sel  = self._temp_var.get()
            date_from_str = self._date_from_var.get().strip()
            date_to_str   = self._date_to_var.get().strip()
            sale_min_str  = self._sale_min_var.get().strip()
            sale_max_str  = self._sale_max_var.get().strip()

            # parse date range (dd/mm/yyyy ค.ศ. จาก DateEntry)
            def _parse_date(s):
                if not s:
                    return None
                try:
                    from datetime import datetime as _dt
                    return _dt.strptime(s, "%d/%m/%Y").date()
                except Exception:
                    return None
            date_from = _parse_date(date_from_str)
            date_to   = _parse_date(date_to_str)

            # parse ยอด range
            try:
                sale_min = float(sale_min_str.replace(",", "")) if sale_min_str else None
            except ValueError:
                sale_min = None
            try:
                sale_max = float(sale_max_str.replace(",", "")) if sale_max_str else None
            except ValueError:
                sale_max = None

            # ── ใช้ cost_benchmarks เป็น base → LEFT JOIN sla_benchmark ──────────
            # ทำให้เห็น SO ทุกตัวที่ติ๊ก ✔ ไม่ใช่แค่ที่มีใน sla_benchmark
            params = []
            cb_where = ["\"Sale Order No.\" IS NOT NULL",
                        "TRIM(\"Sale Order No.\") != ''"]

            if sale_sel != "ทั้งหมด":
                cb_where.append("\"รหัส Sale\" = %s")
                params.append(sale_sel)

            cb_where_sql = " AND ".join(cb_where)

            query = f"""
                SELECT
                    cb.so_number,
                    cb.cb_date,
                    COALESCE(s.user_key, cb.pu_cb)           AS user_key,
                    s.temp,
                    COALESCE(s.started_at, cb.created_at_cb) AS started_at,
                    s.copied_at,
                    s.duration_min,
                    s.closed_reason,
                    s.id                                      AS sla_id,
                    m.memo                                    AS sale_memo
                FROM (
                    SELECT "Sale Order No."  AS so_number,
                           "รหัส Sale"       AS sale_key_cb,
                           "วันที่ขอราคา"    AS cb_date,
                           created_by        AS pu_cb,
                           created_at        AS created_at_cb
                    FROM cost_benchmarks
                    WHERE {cb_where_sql}
                ) cb
                LEFT JOIN sla_benchmark s ON s.so_number = cb.so_number
                LEFT JOIN sla_memo m ON m.so_number = cb.so_number
                WHERE 1=1
                  -- เงื่อนไขเดียวกับ popup งานค้าง: ต้องเคยกด "เริ่มทำ" (มีแถว SLA) หรือติ๊ก ✔ แล้ว
                  -- แถวร่างที่ยังไม่ติ๊ก ✔ และไม่มี SLA ไม่นับเป็นงาน (ไม่งั้นตารางโชว์ "รอ Copy" แต่ popup ไม่มี)
                  AND (s.id IS NOT NULL OR cb.so_number IN (
                        SELECT "Sale Order No." FROM cost_benchmarks WHERE "Select" IN ('✔', 'เทียบ ✔')))
            """

            # date range filter — anchor = copied_at ถ้ามี, ถ้าไม่มีใช้ started_at, ถ้าไม่มีใช้ cb_date
            if date_from:
                query += """
                    AND (
                        COALESCE(s.copied_at, s.started_at)::date >= %s
                        OR (s.started_at IS NULL AND (
                            TO_DATE(LPAD(SPLIT_PART(cb.cb_date,'/',1),2,'0') || '/' ||
                                    LPAD(SPLIT_PART(cb.cb_date,'/',2),2,'0') || '/' ||
                                    CASE WHEN LENGTH(SPLIT_PART(cb.cb_date,'/',3)) = 2
                                         THEN (2500 + SPLIT_PART(cb.cb_date,'/',3)::int - 543)::text
                                         ELSE (SPLIT_PART(cb.cb_date,'/',3)::int - 543)::text END,
                                    'DD/MM/YYYY') >= %s
                        ))
                    )"""
                params.extend([date_from, date_from])
            if date_to:
                query += """
                    AND (
                        COALESCE(s.copied_at, s.started_at)::date <= %s
                        OR (s.started_at IS NULL AND (
                            TO_DATE(LPAD(SPLIT_PART(cb.cb_date,'/',1),2,'0') || '/' ||
                                    LPAD(SPLIT_PART(cb.cb_date,'/',2),2,'0') || '/' ||
                                    CASE WHEN LENGTH(SPLIT_PART(cb.cb_date,'/',3)) = 2
                                         THEN (2500 + SPLIT_PART(cb.cb_date,'/',3)::int - 543)::text
                                         ELSE (SPLIT_PART(cb.cb_date,'/',3)::int - 543)::text END,
                                    'DD/MM/YYYY') <= %s
                        ))
                    )"""
                params.extend([date_to, date_to])
            if user_sel != "ทั้งหมด":
                # ใช้ COALESCE เพื่อรองรับทั้ง row ที่มี SLA (s.user_key) และ รอ Copy (cb.pu_cb)
                query += " AND COALESCE(s.user_key, cb.pu_cb) = %s"
                params.append(user_sel)
            if temp_sel != "ทั้งหมด":
                # match ทั้งค่าตรงตัว (HOT) และตัวแปร (HOT-สั่งผลิต, HOT-ขอราคา ฯลฯ)
                query += " AND (s.temp = %s OR s.temp LIKE %s)"
                params.extend([temp_sel, f"{temp_sel}-%"])

            # 🔧 ทำ dedup ต่อ so_number ที่ระดับ SQL ก่อน LIMIT (เดิม LIMIT 500 ตัดที่ raw row
            # ก่อน dedup ทำให้ filter ที่ตัด row ซ้ำได้เยอะกว่า กลับได้จำนวน SO ไม่ซ้ำมากกว่า filter
            # "ทั้งหมด" ที่ raw row เต็มโควตา 500 ไปกับ SO ซ้ำซ้อนก่อน — ลำดับ dedup ตรงกับฝั่ง pandas
            # ด้านล่าง: copied_at DESC (เอา record ที่ copy เสร็จจริงก่อน) แล้วค่อย started_at ASC)
            query = f"""
                SELECT DISTINCT ON (so_number) * FROM (
                    {query}
                ) _raw
                ORDER BY so_number, copied_at DESC NULLS LAST, started_at ASC
            """
            query = f"""
                SELECT * FROM ({query}) _deduped
                ORDER BY started_at DESC NULLS LAST
                LIMIT 2000
            """

            conn = self.app.get_connection()
            try:
                df = pd.read_sql_query(query, conn, params=params if params else None)

                # dedup: ถ้า SO เดียวกันมีหลาย user ทำ SLA
                # เรียง copied_at DESC ก่อน (record ที่ทำเสร็จขึ้นก่อน) แล้วค่อย started_at ASC
                # เพื่อให้ได้ record ที่ copy เสร็จจริง ไม่ใช่ record ที่เริ่มก่อนแต่ไม่ finish
                if not df.empty:
                    df = df.sort_values(
                        by=["so_number", "copied_at", "started_at"],
                        ascending=[True, False, True],
                        na_position="last"
                    ).drop_duplicates(subset=["so_number"], keep="first")

                if not df.empty:
                    so_list = df["so_number"].dropna().unique().tolist()
                    if so_list:
                        ph = ",".join(["%s"] * len(so_list))

                        # ── 0. sla_extend: approved + pending ────────────────
                        try:
                            ext_df = pd.read_sql_query(f"""
                                SELECT so_number, extend_no, id,
                                       added_minutes, status, approved_by,
                                       reason, reason_other, requested_by
                                FROM   sla_extend
                                WHERE  so_number IN ({ph})
                                ORDER  BY so_number, extend_no
                            """, conn, params=so_list)
                        except Exception:
                            ext_df = pd.DataFrame()

                        if not ext_df.empty:
                            df = df.merge(
                                ext_df.groupby("so_number").apply(lambda g: g.to_dict("records"))
                                      .rename("extends").reset_index(),
                                on="so_number", how="left"
                            )
                        else:
                            df["extends"] = [[] for _ in range(len(df))]

                        # ── cost_benchmarks: order size + product names + sale key ──
                        cb_raw = pd.read_sql_query(f"""
                            SELECT id                     AS cb_id,
                                   "Sale Order No."       AS so_number,
                                   "ต้นทุนรวม (รวมย้าย)"  AS cost_raw,
                                   "ราคาขาย รวม"          AS sale_raw,
                                   "รายการสินค้า"         AS product_name,
                                   "จำนวน"                AS qty,
                                   "ราคาขาย / เส้น"       AS price_per_unit,
                                   "สถานะ"                AS status_cb,
                                   "รหัส Sale"            AS sale_key_cb,
                                   "Order No."            AS order_no,
                                   "WIN RATE %%"          AS win_rate_cb,
                                   "PRIORITY"             AS priority_cb
                            FROM   cost_benchmarks
                            WHERE  "Select" = '✔'
                            AND    "Sale Order No." IN ({ph})
                        """, conn, params=so_list)

                        if not cb_raw.empty:
                            def _to_num(series):
                                return (series.astype(str)
                                        .str.replace(",", "", regex=False)
                                        .str.replace("฿", "", regex=False)
                                        .str.strip()
                                        .pipe(lambda s: pd.to_numeric(s, errors="coerce"))
                                        .fillna(0))

                            cb_raw["cost_num"] = _to_num(cb_raw["cost_raw"])
                            cb_raw["sale_num"] = _to_num(cb_raw["sale_raw"])

                            # รวม product + qty เป็น list of "cb_id|ชื่อ|qty|price"
                            def _join_products(grp):
                                seen = []
                                seen_ids = set()
                                for _, row in grp.iterrows():
                                    name  = str(row.get("product_name", "") or "").strip()
                                    qty   = str(row.get("qty", "") or "").strip()
                                    price = str(row.get("price_per_unit", "") or "").strip()
                                    cb_id = str(row.get("cb_id", "") or "").strip()
                                    if name and cb_id and cb_id not in seen_ids:
                                        seen_ids.add(cb_id)
                                        seen.append(f"{cb_id}|{name}|{qty}|{price}")
                                return ";;".join(seen)

                            # sale_key: เอาค่าแรกที่ไม่ว่างของแต่ละ SO
                            def _first_sale(keys):
                                for k in keys:
                                    k = str(k).strip()
                                    if k and k.lower() not in ("", "nan", "none"):
                                        return k
                                return ""

                            _prod_summary = cb_raw.groupby("so_number").apply(_join_products).rename("products").reset_index()
                            def _so_status(statuses):
                                # ถ้ามีหลาย row ใน SO เดียว เอาค่าแรกที่ไม่ว่าง
                                for s in statuses:
                                    s = str(s).strip()
                                    if s and s.lower() not in ("nan", "none", ""):
                                        return s
                                return "-"

                            # Temp สำรองจากช่อง PRIORITY ของตารางหลัก (ใช้ "แสดงผล" เท่านั้น ไม่เอาไปคำนวณ Target)
                            _TR = {"HOT": 3, "WARM": 2, "COLD": 1}
                            def _best_priority(vals):
                                best = ""
                                for v in vals:
                                    v = str(v).strip().upper()
                                    if v in _TR and (not best or _TR[v] > _TR[best]):
                                        best = v
                                return best

                            cb_summary = cb_raw.groupby("so_number").agg(
                                priority_cb=("priority_cb",  _best_priority),
                                total_cost =("cost_num",     "sum"),
                                total_sales=("sale_num",     "sum"),
                                sku_count  =("cost_num",     "count"),
                                so_status  =("status_cb",   _so_status),
                                sale_key   =("sale_key_cb",  _first_sale),
                                order_no   =("order_no",     _first_sale),
                                win_rate   =("win_rate_cb",  _so_status),
                            ).reset_index()
                            cb_summary = cb_summary.merge(_prod_summary, on="so_number", how="left")
                            df = df.merge(cb_summary, on="so_number", how="left")

                for col in ("total_cost", "total_sales", "sku_count", "so_status", "products", "sale_key", "order_no", "win_rate", "priority_cb"):
                    if col not in df.columns:
                        df[col] = "" if col in ("products", "sale_key", "order_no", "win_rate", "priority_cb") else 0
                df["total_cost"]  = df["total_cost"].fillna(0)
                df["total_sales"] = df["total_sales"].fillna(0)
                df["sku_count"]   = df["sku_count"].fillna(0)
                df["products"]   = df["products"].fillna("")
                df["sale_key"]   = df["sale_key"].fillna("")
                df["win_rate"]   = df["win_rate"].fillna("-")
                if "extends" not in df.columns:
                    df["extends"] = [[] for _ in range(len(df))]
                df["extends"] = df["extends"].apply(lambda x: x if isinstance(x, list) else [])

            finally:
                self.app.release_connection(conn)
                conn = None

            sla_sales_sum = 0.0
            for _, r in df.iterrows():
                started_dt = pd.to_datetime(r["started_at"]) if pd.notna(r["started_at"]) else None
                copied_dt  = pd.to_datetime(r["copied_at"])  if pd.notna(r["copied_at"])  else None
                if copied_dt is not None and str(r.get("closed_reason") or "") == "no_start_time":
                    started_dt = None   # ไม่รู้เวลาเริ่มจริง → ไม่แสดงเวลาเริ่ม และขึ้น "ประเมินไม่ได้" ไม่ให้เกรด
                started  = started_dt.strftime("%H:%M") if started_dt else "-"
                copied   = copied_dt.strftime("%H:%M")  if copied_dt  else "-"
                temp     = str(r["temp"]) if pd.notna(r["temp"]) else "-"
                dur_raw  = r["duration_min"]
                sale_key      = "" if pd.isna(r.get("sale_key")) else str(r.get("sale_key") or "")
                order_no      = "" if pd.isna(r.get("order_no")) else str(r.get("order_no") or "")
                products_full  = "" if pd.isna(r.get("products")) else str(r.get("products") or "")
                total_sales    = float(r.get("total_sales", 0) or 0)
                sales_str      = f"฿{total_sales:,.2f}" if total_sales else "-"
                win_rate_val   = ("" if pd.isna(r.get("win_rate")) else str(r.get("win_rate") or "")).strip() or "-"
                _memo_raw      = r.get("sale_memo")
                memo_val       = str(_memo_raw).strip() if pd.notna(_memo_raw) else ""
                _ss = r.get("so_status", "")
                _ss_raw = str(_ss).strip() if _ss and str(_ss).strip().lower() not in ("nan", "none", "", "-") else ""
                so_status = self._STATUS_LABEL_MAP.get(_ss_raw, _ss_raw) if _ss_raw else "Waiting - รอเซลล์ติดตาม"

                # ── คำนวณ order size และ base target ─────────────────────────
                total_cost  = float(r.get("total_cost", 0) or 0)
                sku_count   = int(r.get("sku_count",  0) or 0)
                is_large    = total_cost >= 100_000 or sku_count > 5

                # แยก temp base (HOT/WARM/COLD), สั่งผลิต flag, และด่วนราคา flag
                temp_raw   = str(temp or "").strip()
                temp_parts = temp_raw.split("-")
                temp_base  = temp_parts[0].strip().upper()   # HOT / WARM / COLD
                is_mto     = "สั่งผลิต" in temp_raw          # Made-to-Order
                # WARM-ด่วนราคา / COLD-ด่วนราคา: ของใช้ไม่ด่วน แต่ต้องตอบราคาเร็วเท่า HOT
                is_price_urgent = "ด่วนราคา" in temp_raw

                if is_mto:
                    base_target = 1440  # สั่งผลิตทุก temp = 24 ชม. (1,440 นาที)
                else:
                    target_map  = self.SLA_TARGET_LARGE if is_large else self.SLA_TARGET_NORMAL
                    base_target = target_map.get("HOT") if is_price_urgent else target_map.get(temp_base)

                order_size = "-"
                if temp_base in self.SLA_TARGET_NORMAL:
                    order_size = "100K+/>5SKU" if is_large else "Normal"
                    if is_mto:
                        order_size += " (สั่งผลิต)"
                    if is_price_urgent:
                        order_size += " (ด่วนราคา)"

                # ── Extend: effective target + สถานะ ─────────────────────────
                extends      = r.get("extends") or []
                approved_add = sum(e["added_minutes"] for e in extends if e.get("status") == "approved")
                pending_ext  = next((e for e in extends if e.get("status") == "pending"), None)
                target       = (base_target + approved_add) if base_target else None

                ext_count = len(extends)
                if ext_count == 0:
                    extend_str = "-"
                elif pending_ext:
                    extend_str = f"รออนุมัติ +{pending_ext['added_minutes']}น."
                elif ext_count == 1:
                    extend_str = f"1x +{extends[0]['added_minutes']}น."
                else:
                    total_add  = sum(e["added_minutes"] for e in extends)
                    extend_str = f"2x +{total_add}น."

                target_str = (f"{target} นาที" if target and target < 60
                              else f"{target//60}h {target%60}m" if target else "-")

                # ── ใช้เวลา + ผลต่าง + 4-level ผล SLA ───────────────────────
                def _fmt(m):
                    m = int(m)
                    return f"{m} นาที" if abs(m) < 60 else f"{m//60}h {abs(m)%60:02d}m"

                def _biz_min(start, end):
                    """คำนวณนาทีเฉพาะเวลาทำงาน จ-ส 08:30-17:30 หักพัก 12:00-13:00"""
                    from datetime import time as _t, timedelta as _td
                    if not start or not end or end <= start:
                        return 0
                    WS, LE, LS, WE = _t(8,30), _t(13,0), _t(12,0), _t(17,30)
                    WORK_DAYS = {0,1,2,3,4,5}
                    def _day(ts, te):
                        s = max(ts, WS); e = min(te, WE)
                        if s >= e: return 0
                        lc = 0
                        if s < LE and e > LS:
                            from datetime import datetime as _dt2
                            lc = ((_dt2.combine(_dt2.today(), min(e,LE)) -
                                   _dt2.combine(_dt2.today(), max(s,LS))).seconds // 60)
                        from datetime import datetime as _dt2
                        return max(0, (_dt2.combine(_dt2.today(), e) -
                                       _dt2.combine(_dt2.today(), s)).seconds // 60 - lc)
                    total = 0
                    cur = start
                    while cur.date() <= end.date():
                        d = cur.date()
                        if cur.weekday() in WORK_DAYS:
                            ds = cur.time() if d == start.date() else WS
                            de = end.time() if d == end.date()   else WE
                            total += _day(ds, de)
                        cur = datetime.combine(d + timedelta(days=1), WS)
                    return total

                def _sla_tag(pct, has_target, mto):
                    # ⚠️ เดิมเป็น "if not has_target or not mto" — ทำให้ order ปกติทุกตัว
                    # (is_mto=False คือไม่ใช่งานสั่งผลิต ซึ่งเป็นกรณีส่วนใหญ่) โดน bypass เป็น
                    # "[ รวดเร็ว ]" ทันทีไม่ว่าจะใช้เวลาเกิน Target แค่ไหนก็ตาม — ตัด "or not mto"
                    # ออก เพราะ target ที่คำนวณไว้ก่อนหน้านี้ (base_target=1440 ถ้า is_mto) รวม
                    # ผลของ MTO ไปแล้ว ไม่ต้องเช็ค mto ซ้ำตรงนี้อีก
                    #
                    # 🟢 [แก้ไข] แถวที่ไม่มี Target (ช่อง ประเภท ว่าง หา base_target ไม่ได้) เดิม
                    # ให้ผ่านเป็น "รวดเร็ว" อัตโนมัติ ทำให้ % รวดเร็วสูงเกินจริง (พบจาก code review)
                    # เปลี่ยนเป็นสถานะ "ประเมินไม่ได้" แยกต่างหาก แล้วตัดออกจากฐานคำนวณ % แทน
                    if not has_target:
                        return "[ ประเมินไม่ได้ ]", "unrated"
                    if pct <= 1.0:
                        return "[ รวดเร็ว ]", "fast"
                    elif pct <= 1.5:
                        return "[ ปานกลาง ]", "medium"
                    else:
                        return "[ ช้า ]", "slow"

                if copied_dt is None and r.get("closed_reason"):
                    # ปิดงานค้างโดยไม่นับ SLA (ไม่ทราบเวลาส่งจริง) — ไม่ให้โชว์ "รอ Copy" และไม่นับเข้าฐาน %
                    diff_str   = "-"
                    if r.get("closed_reason") == "auto_order_no":
                        # มี Order No. แล้ว = ส่งราคาแล้วจริง แค่ไม่มีเวลา copy ให้คำนวณ SLA
                        dur_str    = "ส่งแล้ว"
                        sla_result = "[ ส่งแล้ว (ไม่มีเวลา SLA) ]"
                    else:
                        dur_str    = "-"
                        sla_result = "[ ประเมินไม่ได้ ]"
                    row_tag    = "unrated"
                elif started_dt and copied_dt:
                    # คำนวณ business minutes จาก started_at → copied_at
                    d       = _biz_min(started_dt, copied_dt)
                    dur_str = _fmt(d)
                    if target is not None:
                        diff_val   = d - target
                        diff_str   = (f"+{_fmt(diff_val)}" if diff_val > 0
                                      else ("0 นาที" if diff_val == 0 else _fmt(diff_val)))
                        sla_result, row_tag = _sla_tag(d / target, True, is_mto)
                    else:
                        diff_str   = "-"
                        sla_result, row_tag = _sla_tag(0, False, is_mto)
                elif started_dt and pd.notna(dur_raw):
                    # fallback: ใช้ duration_min จาก DB (เผื่อไม่มี copied_at)
                    d       = int(dur_raw)
                    dur_str = _fmt(d)
                    if target is not None:
                        diff_val   = d - target
                        diff_str   = (f"+{_fmt(diff_val)}" if diff_val > 0
                                      else ("0 นาที" if diff_val == 0 else _fmt(diff_val)))
                        sla_result, row_tag = _sla_tag(d / target, True, is_mto)
                    else:
                        diff_str   = "-"
                        sla_result, row_tag = _sla_tag(0, False, is_mto)
                elif copied_dt:
                    # copied_at มีค่าแต่ started_at หาย → ใช้ duration_min จาก DB หรือแสดงว่าเสร็จ
                    if pd.notna(dur_raw) and int(dur_raw) > 0:
                        d       = int(dur_raw)
                        dur_str = _fmt(d)
                        if target is not None:
                            diff_val   = d - target
                            diff_str   = (f"+{_fmt(diff_val)}" if diff_val > 0
                                          else ("0 นาที" if diff_val == 0 else _fmt(diff_val)))
                            sla_result, row_tag = _sla_tag(d / target, True, is_mto)
                        else:
                            diff_str   = "-"
                            sla_result, row_tag = _sla_tag(0, False, is_mto)
                    else:
                        # copy แล้วแต่ไม่มีทั้ง started_at และ duration_min เลย — ไม่มีทางรู้ได้ว่าใช้
                        # เวลาไปเท่าไหร่ ไม่ควรให้ผ่านเป็น "รวดเร็ว" อัตโนมัติเหมือนเดิม (เหตุผลเดียวกับ
                        # กรณีไม่มี Target — ข้อมูลหายไม่ควรเท่ากับสอบผ่าน)
                        dur_str    = "-"
                        diff_str   = "-"
                        sla_result = "[ ประเมินไม่ได้ ]"
                        row_tag    = "unrated"
                elif pd.isna(r.get("sla_id")) and self._is_legacy_no_sla(r.get("cb_date"), started_dt):
                    # SO เก่าที่ไม่เคยมีแถวใน sla_benchmark (ทำก่อนมีระบบจับเวลา SLA / ไม่เคยกด "เริ่มทำ")
                    # ไม่ใช่งานค้างจริง → ไม่โชว์ "รอ Copy" และไม่ท่วมตัวเลขงานค้าง
                    dur_str    = "ไม่มีข้อมูล SLA"
                    diff_str   = "-"
                    sla_result = "[ ประเมินไม่ได้ ]"
                    row_tag    = "unrated"
                else:
                    dur_str    = "รอ Copy"
                    diff_str   = "-"
                    sla_result = "[ ดำเนินการ ]"
                    row_tag    = "pending"

                # filter ยอด Sum of ราคาขาย
                if sale_min is not None and total_sales < sale_min:
                    continue
                if sale_max is not None and total_sales > sale_max:
                    continue

                sla_sales_sum += total_sales

                # 🟢 [ตามที่ PM ขอ] Waiting ต้องมีวันหมดอายุ: ยังเป็น Waiting (เซลล์ยังไม่ใส่สถานะ/เหตุผลเลย) และ
                # ส่งราคาไปแล้วเกินจำนวน "วันทำงาน" ตาม Temp (HOT 12 / WARM 28 / COLD 45 วัน) ให้แสดงเป็น
                # "แพ้อัตโนมัติ - เซลล์ขาดการติดตาม (L-FLW)" นับจากเวลาส่งราคาใน SLA (copied_at) ด้วย
                # _biz_min ตัวเดียวกับ SLA (จ-ส 08:30-17:30 หักพัก = วันละ 480 นาที ไม่นับวันอาทิตย์)
                # Temp ว่าง/"ไม่แจ้ง" ใช้กฎ WARM — แสดงผลบนหน้าจออย่างเดียว ไม่แก้ข้อมูลใน DB
                # แถวที่เซลล์ใส่สถานะแล้วจะไม่ถูกแตะ เซลล์อัปเดตเป็น WIN/LOSE ทีหลังได้ตามปกติ
                if not _ss_raw and copied_dt is not None:
                    _limit_days = self.WAITING_EXPIRE_WORKDAYS.get(temp_base, self.WAITING_EXPIRE_WORKDAYS["WARM"])
                    if _biz_min(copied_dt, datetime.now()) > _limit_days * self.WORKDAY_MINUTES:
                        so_status = "แพ้อัตโนมัติ - เซลล์ขาดการติดตาม (L-FLW)"

                sale_key_short =sale_key.split("-")[0] if sale_key and "-" in sale_key else sale_key
                _pcb = r.get("priority_cb")
                temp_disp = temp if temp != "-" else ((str(_pcb).strip() if pd.notna(_pcb) else "") or "-")
                row_vals = (r["so_number"], order_no or "-", sale_key_short, r["user_key"], win_rate_val, temp_disp,
                            started, copied, dur_str,
                            order_size, target_str, extend_str,
                            diff_str, sla_result, so_status, sales_str)
                iid = self.tree.insert("", "end", values=row_vals, tags=(row_tag,))
                self._export_rows.append(row_vals)   # เก็บ full product text สำหรับ export
                if products_full:
                    self._products_map[iid] = products_full
                self._memo_map[iid] = memo_val
                if pending_ext:
                    reason_display = str(pending_ext.get("reason") or "-")
                    if pending_ext.get("reason") == "อื่นๆ" and pending_ext.get("reason_other"):
                        reason_display = f"อื่นๆ: {pending_ext['reason_other']}"
                    self._extend_map[iid] = {
                        "so_number":  r["so_number"],
                        "extend_id":  pending_ext["id"],
                        "extend_no":  pending_ext["extend_no"],
                        "added_min":  pending_ext["added_minutes"],
                        "pu":         r["user_key"],
                        "reason":     reason_display,
                    }
        except Exception as e:
            print(f"SLADashboard load error: {e}")
        finally:
            # อัพเดต summary bar
            total     = len(self.tree.get_children())
            done_cnt  = sum(1 for iid in self.tree.get_children()
                            if "ดำเนินการ" not in str(self.tree.item(iid, "values")))
            pending_cnt = total - done_cnt
            # นับตาม tag แม่นยำกว่า — "unrated" นับเป็น "เสร็จแล้ว" ด้วย (copy แล้วจริง แค่ให้เกรดไม่ได้)
            # ไม่ใช่ "รอ Copy" (ยังไม่ได้บันทึกว่าเสร็จ)
            done_cnt    = sum(1 for iid in self.tree.get_children()
                              if self.tree.item(iid, "tags") and
                              self.tree.item(iid, "tags")[0] in ("fast", "medium", "slow", "unrated"))
            unrated_cnt = sum(1 for iid in self.tree.get_children()
                              if self.tree.item(iid, "tags") and
                              self.tree.item(iid, "tags")[0] == "unrated")
            pending_cnt = total - done_cnt
            sla_sales_sum = locals().get("sla_sales_sum", 0.0)
            unrated_note = f"  |  ⚠️ ประเมินไม่ได้ {unrated_cnt}" if unrated_cnt else ""
            self._summary_label.configure(
                text=f"รวมทั้งหมด  {total}  Order  |  ✅ เสร็จแล้ว  {done_cnt}  |  ⏳ รอ Copy  {pending_cnt}{unrated_note}")
            self._summary_sales_label.configure(
                text=f"💰 Sum of ราคาขาย: ฿{sla_sales_sum:,.2f}")

            # อัพเดต % ของแต่ละสีในแถบ Legend ตามสัดส่วนจริงของ order ทั้งหมดที่แสดงอยู่
            # 🟢 [แก้ไข] แถวที่ "ประเมินไม่ได้" (ไม่มี Target/ไม่มีข้อมูลเวลา) ตัดออกจากฐานคำนวณ % ของ
            # รวดเร็ว/ปานกลาง/ช้า/ดำเนินการ ไปเลย (โชว์ % ของตัวเองแยกต่างหาก) กันไม่ให้ดึงตัวเลข %
            # ของสถานะอื่นให้เพี้ยนไปจากความเป็นจริง (พบจาก code review — แต่ก่อนนับปนกับ "รวดเร็ว")
            if hasattr(self, "_legend_labels"):
                tag_counts = {"fast": 0, "medium": 0, "slow": 0, "pending": 0, "unrated": 0}
                for iid in self.tree.get_children():
                    tags = self.tree.item(iid, "tags")
                    if tags and tags[0] in tag_counts:
                        tag_counts[tags[0]] += 1
                base_total = total - tag_counts["unrated"]   # ฐานคำนวณของ 4 สถานะที่ประเมินได้จริง
                for tag, (lbl, label) in self._legend_labels.items():
                    if tag == "unrated":
                        pct = (tag_counts[tag] / total * 100) if total else 0
                    else:
                        pct = (tag_counts[tag] / base_total * 100) if base_total else 0
                    lbl.configure(text=f"{label}  {pct:.0f}%")

            self.after_idle(self._paint_status_cells)

    # ── per-cell color สำหรับคอลัม "สถานะ" ─────────────────────────────────
    # Waiting ค้างเกินกี่ "วันทำงาน" (จ-ส) นับจากเวลาส่งราคา ถือว่าแพ้อัตโนมัติ — แยกตาม Temp
    WAITING_EXPIRE_WORKDAYS = {"HOT": 12, "WARM": 28, "COLD": 45}
    WORKDAY_MINUTES = 480   # 08:30-17:30 หักพัก 1 ชม. = 8 ชม./วัน

    _STATUS_LABEL_MAP = {
        "L-PRC-1": "L-PRC-1 แพงกว่า (ราคา)",
        "L-PRC-2": "L-PRC-2 แพงกว่า (ราคา+ส่วนลด)",
        "L-LOC":   "L-LOC ทำเลไม่ได้เปรียบ",
        "L-SPC":   "L-SPC สเปคไม่ตรง",
        "L-CHG":   "L-CHG ราคาเปลี่ยนกะทันหัน",
        "L-DEL":   "L-DEL ส่งช้า",
        "L-QTY":   "L-QTY MOQ สูงเกิน",
        "L-SPD":   "L-SPD กระบวนการช้า",
        "L-FLW":   "L-FLW การติดตามพลาด",
        "L-INF":   "L-INF ข้อมูลไม่ครบ",
        "U-TRM":   "U-TRM เงื่อนไขการค้า",
        "U-LCK":   "U-LCK ล็อคซัพพลายเออร์",
        "U-CON":   "U-CON สัญญาผูกมัด",
        "U-CNC":   "U-CNC ลูกค้ายกเลิก",
        "U-BID":   "U-BID ประมูล/โปรเจกต์",
        "U-MKT":   "U-MKT ตลาด/คู่แข่ง",
        "L-UNK":   "L-UNK ไม่ทราบสาเหตุ",
    }

    # ตรงกับ popup_cols["PRIORITY"] ใน cost_benchmark.py ทุกตัวอักษร — ต้องแก้คู่กันถ้าจะเปลี่ยน
    _TEMP_OPTIONS = ["HOT", "WARM", "COLD", "HOT-สั่งผลิต", "WARM-สั่งผลิต", "COLD-สั่งผลิต", "WARM-ด่วนราคา", "COLD-ด่วนราคา", "ไม่แจ้ง"]

    # ตรงกับ popup_cols["Select"] ใน cost_benchmark.py ทุกตัวอักษร — ต้องแก้คู่กันถ้าจะเปลี่ยน
    _SELECT_OPTIONS = ["✔", "เทียบ", "เทียบ ✔", "เทียบเพื่อชุบ", "เทียบเพื่อชุบ ✔",
                       "คู่แข่ง-มีใบเสนอราคา", "คู่แข่ง-ไม่มีใบเสนอราคา"]
    # ตัวเลือกย่อ สำหรับเมนูแก้ Select แบบเร็วใน popup ของหน้า SLA เท่านั้น
    # (คนละอันกับ _SELECT_OPTIONS เต็มที่ cost_benchmark.py ใช้ — ที่นี่ตัดเหลือแค่ที่ใช้บ่อย)
    _ROW_SELECT_QUICK_OPTIONS = ["✔", "เทียบ"]

    # ตรงกับ status_opts ใน cost_benchmark.py ทุกตัวอักษร — ต้องแก้คู่กันถ้าจะเปลี่ยน
    _STATUS_OPTIONS = [
        "WIN", "STOCK", "ยกเลิก", "Waiting - รอเซลล์ติดตาม",
        "L-PRC-1 มีราคา ราคาแพ้คู่แข่ง เสปคเดียวกัน",
        "L-PRC-2 ไม่มีราคา ราคาแพ้คู่แข่ง เสปคเดียวกัน",
        "L-LOC แพ้พิกัด/ค่าขนส่ง",
        "L-SPC ไม่มีสินค้า/แบรนด์ที่ต้องการ",
        "L-CHG ลูกค้าเปลี่ยนสเปก",
        "L-DEL Lead Time ไม่ได้",
        "L-QTY คุณภาพ/ใบเซอร์ไม่ผ่านเกณฑ์",
        "L-SPD ส่งราคาช้า(Late Quote)",
        "L-FLW ขาดการติดตาม",
        "L-INF ข้อมูลสเปกไม่ถูกต้อง",
        "U-TRM เครดิตไม่ตรงนโยบาย",
        "U-LCK สเปกล็อค/แบรนด์ล็อค",
        "U-CON ความสัมพันธ์ส่วนตัว",
        "U-CNC ยกเลิกโครงการ/งานพับ",
        "U-BID รอผลประมูล(Bid Pipeline)",
        "U-MKT สินค้าขาดตลาด",
        "L-UNK ไม่ได้ติดตามสาเหตุ",
    ]

    _STATUS_CELL_COLORS = {
        # เขียว — ชนะได้ถ้าแก้ด้านนี้
        "L-PRC-1": ("#DCFCE7", "#166534"),
        "L-PRC-2": ("#DCFCE7", "#166534"),
        "L-LOC":   ("#DCFCE7", "#166534"),
        "L-SPC":   ("#DCFCE7", "#166534"),
        "L-CHG":   ("#DCFCE7", "#166534"),
        "L-DEL":   ("#DCFCE7", "#166534"),
        "L-QTY":   ("#DCFCE7", "#166534"),
        # ส้ม — ปัญหากระบวนการ
        "L-SPD":   ("#FED7AA", "#9A3412"),
        "L-FLW":   ("#FED7AA", "#9A3412"),
        "L-INF":   ("#FED7AA", "#9A3412"),
        # ม่วง — ปัจจัยภายนอก ควบคุมไม่ได้
        "U-TRM":   ("#EDE9FE", "#5B21B6"),
        "U-LCK":   ("#EDE9FE", "#5B21B6"),
        "U-CON":   ("#EDE9FE", "#5B21B6"),
        "U-CNC":   ("#EDE9FE", "#5B21B6"),
        "U-BID":   ("#EDE9FE", "#5B21B6"),
        "U-MKT":   ("#EDE9FE", "#5B21B6"),
        # เทา — ไม่ทราบสาเหตุ
        "L-UNK":   ("#F3F4F6", "#374151"),
    }

    def _paint_status_cells(self):
        # ลบ label เก่าออกก่อน
        for lbl in self._status_cell_labels:
            try:
                lbl.destroy()
            except Exception:
                pass
        self._status_cell_labels = []

        col_ids = [c[0] for c in self.COLS]
        try:
            status_idx = col_ids.index("สถานะ W/L")
        except ValueError:
            return

        font_obj = ("Tahoma", 10)
        for iid in self.tree.get_children():
            vals = self.tree.item(iid, "values")
            if len(vals) <= status_idx:
                continue
            raw = str(vals[status_idx]).strip()
            if not raw or raw == "-":
                continue
            code = raw.split()[0]
            colors = self._STATUS_CELL_COLORS.get(code)
            if not colors:
                continue
            bg, fg = colors
            bbox = self.tree.bbox(iid, f"#{status_idx + 1}")
            if not bbox:
                continue
            x, y, w, h = bbox
            lbl = tk.Label(self.tree, text=raw, bg=bg, fg=fg,
                           font=font_obj, anchor="center",
                           relief="flat", bd=0)
            lbl.place(x=x, y=y, width=w, height=h)
            lbl.bind("<Button-1>", lambda e, i=iid: (
                self.tree.selection_set(i),
                self.tree.focus(i),
            ))
            lbl.bind("<Double-Button-1>", lambda e, i=iid: self._on_row_double_click_iid(i))
            lbl.bind("<MouseWheel>", lambda e: self.tree.yview_scroll(
                int(-1 * (e.delta / 120)), "units"))
            self._status_cell_labels.append(lbl)

    def _update_so_status(self, so_number, new_status):
        """อัปเดต 'สถานะ' ใน cost_benchmarks — ทับได้ (รวมถึงแถวที่ตั้งไว้แล้ว) ตราบใดที่ทุกแถว
        ของ SO นั้นมีสถานะเดิม 'เหมือนกันหมด' (หรือยังว่างบางแถว) เพื่อไม่ให้เผลอไปรวมสถานะที่
        purchasing ตั้งใจแยกไว้ต่างกันในแต่ละสินค้าให้กลายเป็นค่าเดียวกันโดยไม่ได้ตั้งใจ"""
        conn = self.app.get_connection()
        try:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT DISTINCT "สถานะ" FROM cost_benchmarks
                WHERE "Sale Order No." = %s AND "Select" IN ('✔', 'เทียบ ✔', 'เทียบเพื่อชุบ ✔')
            """, (so_number,))
            existing = {str(r[0]).strip() for r in cursor.fetchall() if r[0] and str(r[0]).strip()}
            if len(existing) > 1:
                messagebox.showinfo(
                    "แก้ไขไม่ได้",
                    f"SO {so_number} มีสถานะต่างกันอยู่แล้วในแต่ละแถวของตารางเทียบราคา\n"
                    f"กรุณาแก้ไขทีละแถวในหน้าตารางเทียบราคาโดยตรง",
                    parent=self)
                return

            cursor.execute("""
                UPDATE cost_benchmarks
                SET    "สถานะ" = %s
                WHERE  "Sale Order No." = %s
                       AND "Select" IN ('✔', 'เทียบ ✔', 'เทียบเพื่อชุบ ✔')
            """, (new_status, so_number))
            updated = cursor.rowcount
            conn.commit()
        except Exception:
            conn.rollback()
            traceback.print_exc()
            messagebox.showerror("ผิดพลาด", "บันทึกสถานะไม่สำเร็จ", parent=self)
            return
        finally:
            self.app.release_connection(conn)

        # รีเฟรชแท็บ "เทียบราคา" และ "Dashboard เทียบราคา" ให้เห็นผลทันที ไม่ต้องออกเข้าใหม่
        for attr, method in (("cost_benchmark_view", "_load_from_db"),
                             ("dashboard_cost_view", "_load_data_from_db")):
            widget = getattr(self.app, attr, None)
            if widget is not None:
                try:
                    getattr(widget, method)()
                except Exception:
                    traceback.print_exc()

        messagebox.showinfo("บันทึกสำเร็จ",
                             f"อัปเดตสถานะ {updated} แถว สำหรับ SO {so_number}\n"
                             f"มีผลกับตารางเทียบราคาและ Dashboard เทียบราคาด้วย",
                             parent=self)
        self._load()

    def _update_so_temp(self, so_number, user_key, new_temp):
        """อัปเดต Temp: sla_benchmark.temp เฉพาะแถวของ SO+PU คนนี้ (ไม่กระทบ PU คนอื่นที่เคยรับงาน
        SO เดียวกัน) และอัปเดต cost_benchmarks.PRIORITY ด้วยแบบเดียวกับสถานะ W/L —
        ทับได้ถ้าทุกแถวเดิมของ SO นั้นมีค่าเหมือนกันหมด (หรือยังว่าง) เท่านั้น"""
        conn = self.app.get_connection()
        try:
            cursor = conn.cursor()
            cursor.execute(
                "UPDATE sla_benchmark SET temp = %s WHERE so_number = %s AND user_key = %s",
                (new_temp, so_number, user_key)
            )
            sla_updated = cursor.rowcount

            if sla_updated == 0:
                # ยังไม่เคยมีแถว SLA ของ SO+PU นี้ (เช่น SO ที่ยังไม่เคยเข้า flow ปกติ)
                # สร้างแถวใหม่ — ใช้ created_at ของ cost_benchmarks เป็น started_at แทน now()
                # เพื่อไม่ให้ไปรีเซ็ตนาฬิกา SLA ของ SO นี้ผิดจากที่หน้าตารางเคย fallback แสดงไว้
                cursor.execute("""
                    SELECT MIN(created_at) FROM cost_benchmarks WHERE "Sale Order No." = %s
                """, (so_number,))
                row = cursor.fetchone()
                started_at = row[0] if row and row[0] else None
                cursor.execute("""
                    INSERT INTO sla_benchmark (so_number, user_key, started_at, temp)
                    VALUES (%s, %s, COALESCE(%s, now()), %s)
                    ON CONFLICT (so_number, user_key) DO UPDATE SET temp = EXCLUDED.temp
                """, (so_number, user_key, started_at, new_temp))
                sla_updated = cursor.rowcount

            cursor.execute("""
                SELECT DISTINCT "PRIORITY" FROM cost_benchmarks
                WHERE "Sale Order No." = %s AND "Select" IN ('✔', 'เทียบ ✔', 'เทียบเพื่อชุบ ✔')
            """, (so_number,))
            existing = {str(r[0]).strip() for r in cursor.fetchall() if r[0] and str(r[0]).strip()}
            cb_updated = 0
            if len(existing) <= 1:
                cursor.execute("""
                    UPDATE cost_benchmarks
                    SET    "PRIORITY" = %s
                    WHERE  "Sale Order No." = %s
                           AND "Select" IN ('✔', 'เทียบ ✔', 'เทียบเพื่อชุบ ✔')
                """, (new_temp, so_number))
                cb_updated = cursor.rowcount
            conn.commit()
        except Exception:
            conn.rollback()
            traceback.print_exc()
            messagebox.showerror("ผิดพลาด", "บันทึก Temp ไม่สำเร็จ", parent=self)
            return
        finally:
            self.app.release_connection(conn)

        for attr, method in (("cost_benchmark_view", "_load_from_db"),
                             ("dashboard_cost_view", "_load_data_from_db")):
            widget = getattr(self.app, attr, None)
            if widget is not None:
                try:
                    getattr(widget, method)()
                except Exception:
                    traceback.print_exc()

        notes = []
        if not cb_updated:
            notes.append("ตารางเทียบราคามีหลายแถวที่ PRIORITY ต่างกันอยู่แล้ว จึงยังไม่ทับ "
                         "— กรุณาแก้ทีละแถวในหน้าตารางเทียบราคาถ้าต้องการ")
        if not sla_updated:
            notes.append("SO นี้ยังไม่เคยเริ่มติดตาม SLA (ไม่มีข้อมูลใน sla_benchmark) "
                         "จึงอัปเดตได้แค่ตารางเทียบราคา ส่วน Temp ในตาราง SLA จะยังคงว่างจนกว่าจะเริ่มมีการติดตามจริง")
        note = ("\n\n" + "\n".join(f"- {n}" for n in notes)) if notes else ""
        messagebox.showinfo("บันทึกสำเร็จ", f"อัปเดต Temp สำหรับ SO {so_number} เรียบร้อยแล้ว{note}",
                             parent=self)
        self._load()

    def _update_so_memo(self, so_number, memo_text):
        """บันทึก Sale Memo — ผูกกับ SO ตรงๆ (1 SO = 1 memo, ทับข้อความล่าสุดเสมอ)
        เก็บในตาราง sla_memo แยกต่างหาก ไม่ปนกับ cost_benchmarks/sla_benchmark"""
        conn = self.app.get_connection()
        try:
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO sla_memo (so_number, memo, updated_by, updated_at)
                VALUES (%s, %s, %s, now())
                ON CONFLICT (so_number) DO UPDATE
                SET memo = EXCLUDED.memo, updated_by = EXCLUDED.updated_by, updated_at = now()
            """, (so_number, memo_text, getattr(self.app, "current_user_key", None)))
            conn.commit()
        except Exception:
            conn.rollback()
            traceback.print_exc()
            messagebox.showerror("ผิดพลาด", "บันทึก Sale Memo ไม่สำเร็จ", parent=self)
            return
        finally:
            self.app.release_connection(conn)

        messagebox.showinfo("บันทึกสำเร็จ", f"บันทึก Sale Memo สำหรับ SO {so_number} เรียบร้อยแล้ว",
                             parent=self)
        self._load()

    def _update_row_select(self, cb_id, new_select, so_number=None):
        """แก้ 'Select' ของแถวสินค้าเดียว (cost_benchmarks.id) — ไม่ใช่ทั้ง SO
        ถ้าเปลี่ยนออกจาก ✔ แถวนั้นจะหลุดจากยอด Sum/รายการที่นับใน popup นี้ทันที
        คืนค่ายอดรวม (SUM ราคาขาย รวม ของแถวที่ยัง ✔) ของ SO นั้นหลังอัปเดต ให้ popup เอาไปอัปเดต
        label ยอดรวมของตัวเองได้ทันที ไม่ต้องรอปิด-เปิดใหม่"""
        conn = self.app.get_connection()
        new_total = None
        try:
            cursor = conn.cursor()
            cursor.execute(
                'UPDATE cost_benchmarks SET "Select" = %s WHERE id = %s',
                (new_select, cb_id)
            )
            conn.commit()
        except Exception:
            conn.rollback()
            traceback.print_exc()
            messagebox.showerror("ผิดพลาด", "แก้ไข Select ไม่สำเร็จ", parent=self)
            self.app.release_connection(conn)
            return None

        # คำนวณยอดรวมใหม่แยกต่างหาก — พลาดตรงนี้ไม่ควรทำให้การอัปเดต Select ที่สำเร็จแล้วหายไปด้วย
        if so_number:
            try:
                cursor.execute("""
                    SELECT COALESCE(SUM(CAST(REPLACE(REPLACE("ราคาขาย รวม"::text,'฿',''),',','') AS NUMERIC)), 0)
                    FROM cost_benchmarks
                    WHERE "Sale Order No." = %s AND "Select" = '✔'
                """, (so_number,))
                new_total = float(cursor.fetchone()[0])
            except Exception:
                conn.rollback()
                traceback.print_exc()
        self.app.release_connection(conn)

        for attr, method in (("cost_benchmark_view", "_load_from_db"),
                             ("dashboard_cost_view", "_load_data_from_db")):
            widget = getattr(self.app, attr, None)
            if widget is not None:
                try:
                    getattr(widget, method)()
                except Exception:
                    traceback.print_exc()
        self._load()
        return new_total

    def _on_row_double_click_iid(self, iid):
        products_raw = self._products_map.get(iid, "")
        if not products_raw:
            return
        self.tree.selection_set(iid)
        bbox = self.tree.bbox(iid)
        if bbox and hasattr(self, '_on_double_click'):
            fake_event = type("E", (), {"y": bbox[1] + 5})()
            self._on_double_click(fake_event)

    @staticmethod
    def _calc_work_minutes(start, end, holidays: set) -> int:
        """นับนาทีทำงานจริง จ-ส 08:30-12:00 และ 13:00-17:30 ไม่รวมวันหยุด"""
        from datetime import datetime, time, timedelta
        WORK_SEGS = [(time(8, 30), time(12, 0)), (time(13, 0), time(17, 30))]
        MINS_PER_DAY = sum(int((e.hour*60+e.minute) - (s.hour*60+s.minute)) for s, e in WORK_SEGS)

        if start >= end:
            return 0
        total = 0
        cur = start
        while cur.date() <= end.date():
            # วันอาทิตย์ (weekday=6) หรือวันหยุด → ข้าม
            if cur.weekday() == 6 or cur.date() in holidays:
                cur = datetime.combine(cur.date() + timedelta(days=1), time(0, 0))
                continue
            for seg_start, seg_end in WORK_SEGS:
                s = datetime.combine(cur.date(), seg_start)
                e = datetime.combine(cur.date(), seg_end)
                # clip กับ start/end จริง
                s = max(s, start)
                e = min(e, end)
                if e > s:
                    total += int((e - s).total_seconds() // 60)
            cur = datetime.combine(cur.date() + timedelta(days=1), time(0, 0))
        return total

    @staticmethod
    def _is_legacy_no_sla(cb_date, started_dt, grace_days=2):
        """SO ที่ไม่มีแถว SLA และ "วันที่ขอราคา" เก่ากว่า grace_days วัน → ถือเป็นข้อมูลเก่า ไม่ใช่งานค้าง
        (วันที่ในตารางเป็น d/m/yy แบบ พ.ศ. 2 หลัก หรือ 4 หลัก; ถ้าอ่านไม่ได้ใช้เวลาเริ่ม/สร้างแทน)"""
        from datetime import datetime as _d, timedelta as _td
        limit = _d.now() - _td(days=grace_days)
        try:
            dd, mm, yy = [int(x) for x in str(cb_date).strip().split("/")[:3]]
            yy = (2500 + yy if yy < 100 else yy) - 543
            return _d(yy, mm, dd) < limit
        except Exception:
            pass
        try:
            return started_dt is not None and started_dt.to_pydatetime().replace(tzinfo=None) < limit
        except Exception:
            return False

    def _show_pending_popup(self):
        """Popup แสดงรายการงานค้าง (รอ Copy) ทุกคน"""
        import tkinter as tk
        from customtkinter import CTkToplevel, CTkLabel, CTkFont, CTkFrame
        from tkinter import ttk
        from datetime import datetime as _dt

        conn = None
        try:
            conn = self.app.get_connection()
            cur = conn.cursor()
            # ปิดอัตโนมัติ: SO ที่ติ๊ก ✔ และมี Order No. จริงแล้ว = ออกใบเสนอราคาไปแล้ว แต่ PU ไม่ได้ copy ผ่านจุดที่ระบบจับ
            # ไม่ใส่ copied_at (ไม่รู้เวลาส่งจริง) → ทำเครื่องหมาย closed_reason ไม่นับเข้าสถิติ SLA และไม่โผล่ค้างอีก
            try:
                cur.execute("""
                    UPDATE sla_benchmark s
                    SET closed_reason = 'auto_order_no', closed_at = NOW()
                    WHERE s.copied_at IS NULL AND s.closed_reason IS NULL
                      AND s.so_number IN (
                          SELECT "Sale Order No." FROM cost_benchmarks
                          WHERE "Select" = '✔'
                            AND "Sale Order No." IS NOT NULL AND TRIM("Sale Order No.") != ''
                            AND TRIM(COALESCE("Order No.", '')) NOT IN ('', '-', 'รอแจ้ง', 'หมด')
                      )
                """)
                conn.commit()
            except Exception as _e:
                print(f"auto-close pending SLA error: {_e}")
                conn.rollback()
            # 🔧 FULL OUTER JOIN — เดิมใช้ sla_benchmark เป็นตารางหลัก เลยไม่เห็น SO ที่ติ๊ก ✔
            # ไว้แล้วแต่ยังไม่มีใครกด "เริ่มทำ" เลย (ไม่มีแถวใน sla_benchmark)
            # ใช้ LEFT JOIN จาก cb ฝั่งเดียวก็ไม่ได้เหมือนกัน เพราะ SO ที่เริ่มทำไปแล้วหลายตัว
            # ไม่มีแถว cost_benchmarks ที่ Select='✔' ตรงกันพอดี (เช่น SO เลขที่พิมพ์เอง) จะหายไป
            # FULL OUTER JOIN เก็บครบทั้ง 2 ฝั่ง: (1) เริ่มทำแล้วแต่ยังไม่ copy — ไม่จำกัดช่วงเวลา
            # (2) ติ๊ก ✔ ไว้แต่ยังไม่เคยเริ่มทำ — จำกัดแค่ 2 วันล่าสุด กันของเก่าท่วม popup
            cur.execute("""
                SELECT
                    COALESCE(cb.so_number, s.so_number)     AS so_number,
                    COALESCE(s.user_key, cb.pu_cb)          AS pu,
                    cb.temp_cb                               AS temp,
                    s.started_at,
                    cb.order_no                              AS order_no,
                    cb.sale_key_cb                           AS sale_key,
                    cb.total_sales                           AS total_sales
                FROM (
                    SELECT
                        "Sale Order No."            AS so_number,
                        MAX("PRIORITY")             AS temp_cb,
                        MAX("รหัส Sale")            AS sale_key_cb,
                        MAX("Order No.")            AS order_no,
                        SUM(CAST(REPLACE(REPLACE("ราคาขาย รวม"::text,'฿',''),',','') AS NUMERIC)) AS total_sales,
                        MAX("created_by")           AS pu_cb,
                        MAX("created_at")           AS created_at_cb
                    FROM cost_benchmarks
                    WHERE "Select" = '✔'
                      AND "Sale Order No." IS NOT NULL AND TRIM("Sale Order No.") != ''
                    GROUP BY "Sale Order No."
                ) cb
                FULL OUTER JOIN sla_benchmark s ON s.so_number = cb.so_number
                WHERE s.copied_at IS NULL AND s.closed_reason IS NULL
                  AND (
                        s.started_at IS NOT NULL
                        OR (s.so_number IS NULL AND cb.created_at_cb >= (CURRENT_DATE - INTERVAL '1 day')
                            AND TRIM(COALESCE(cb.order_no, '')) IN ('', '-', 'รอแจ้ง', 'หมด'))
                      )
                ORDER BY s.started_at ASC NULLS FIRST
            """)
            rows = cur.fetchall()

            # ดึง holidays
            try:
                cur.execute("SELECT holiday_date FROM company_holidays")
                holidays = {r2[0] for r2 in cur.fetchall()}
            except Exception:
                holidays = set()

            # ดึง products สำหรับ double-click
            so_list = [r[0] for r in rows if r[0]]
            products_map = {}
            if so_list:
                ph = ",".join(["%s"] * len(so_list))
                cur.execute(f"""
                    SELECT "Sale Order No.",
                           STRING_AGG("รายการสินค้า" || '|' || COALESCE("จำนวน"::text,'-') || '|' || COALESCE("ราคาขาย / เส้น"::text,'-'), ';;')
                    FROM cost_benchmarks
                    WHERE "Sale Order No." IN ({ph})
                      AND "Select" = '✔'
                    GROUP BY "Sale Order No."
                """, so_list)
                for so, prod in cur.fetchall():
                    products_map[so] = prod or ""
        except Exception as e:
            from tkinter import messagebox
            messagebox.showerror("Error", str(e))
            return
        finally:
            if conn:
                self.app.release_connection(conn)

        pop = CTkToplevel(self)
        pop.title("⏳ งานค้าง — รอ Copy Short Note")
        pop.grab_set()
        self._center_popup(pop, 1100, 580)

        from customtkinter import CTkButton
        _count = {"n": len(rows)}
        count_lbl = CTkLabel(pop, text=f"⏳  งานค้างทั้งหมด {_count['n']} รายการ",
                             font=CTkFont(size=14, weight="bold"))
        count_lbl.pack(anchor="w", padx=16, pady=(12, 4))

        cols = [
            ("SO Number",       180),
            ("PU",               70),
            ("Priority",         65),
            ("Order No.",        90),
            ("Sale",             90),
            ("เวลาเริ่มทำ",      130),
            ("ค้างมาแล้ว",        90),
            ("Sum ราคาขาย",     120),
        ]
        frame = CTkFrame(pop, fg_color="white")
        frame.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        style = ttk.Style()
        style.configure("Pending.Treeview", font=("Tahoma", 11), rowheight=28)
        style.configure("Pending.Treeview.Heading", font=("Tahoma", 11, "bold"))

        tree = ttk.Treeview(frame, columns=[c[0] for c in cols],
                            show="headings", style="Pending.Treeview",
                            selectmode="extended")
        for col, w in cols:
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor="center")
        tree.column("SO Number", anchor="w")
        tree.column("Sale", anchor="w")

        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)

        tree.tag_configure("hot",  background="#FEE2E2")
        tree.tag_configure("warm", background="#FEF9C3")
        tree.tag_configure("cold", background="#DBEAFE")

        from datetime import datetime as _dt2
        _now = _dt2.now()
        iid_to_so = {}
        iid_to_pu = {}
        for r in rows:
            so, pu, temp, started_at, order_no, sale_key, total_sales = r
            started_str = started_at.strftime("%d/%m/%y %H:%M") if started_at else "-"
            if started_at:
                work_mins = self._calc_work_minutes(started_at.replace(tzinfo=None), _now, holidays)
                h, m = divmod(work_mins, 60)
                elapsed_str = f"{h}h {m}m"
            else:
                elapsed_str = "-"
            sales_str = f"฿{float(total_sales):,.2f}" if total_sales else "-"
            tag = (temp or "").upper()
            tag = "hot" if tag == "HOT" else "warm" if tag == "WARM" else "cold" if tag == "COLD" else ""
            iid = tree.insert("", "end", values=(
                so or "-",
                pu or "-",
                temp or "-",
                order_no or "-",
                (sale_key or "-").split("-")[0] if sale_key and "-" in (sale_key or "") else (sale_key or "-"),
                started_str,
                elapsed_str,
                sales_str,
            ), tags=(tag,) if tag else ())
            if so:
                iid_to_so[iid] = so
                iid_to_pu[iid] = pu or "HR"

        def _on_pending_dblclick(event):
            iid = tree.identify_row(event.y)
            if not iid:
                return
            so = iid_to_so.get(iid)
            if not so:
                return
            products_raw = products_map.get(so, "")
            if not products_raw:
                return
            items = []
            for entry in products_raw.split(";;"):
                parts = entry.split("|")
                name  = parts[0].strip() if len(parts) > 0 else ""
                qty   = parts[1].strip() if len(parts) > 1 else "-"
                price = parts[2].strip() if len(parts) > 2 else "-"
                if name:
                    items.append((name, qty, price))
            vals = tree.item(iid, "values")
            temp_val = vals[2] if vals else "-"
            sales_val = vals[7] if vals else "-"
            TEMP_COLOR_MAP = {"HOT": "#EF4444", "WARM": "#F59E0B", "COLD": "#3B82F6"}
            temp_bg = TEMP_COLOR_MAP.get(str(temp_val).strip().upper(), "#6B7280")

            import tkinter as tk
            import tkinter.ttk as ttk2
            pop2 = tk.Toplevel(pop)
            pop2.title("รายการสินค้า")
            pop2.grab_set()
            self._center_popup(pop2, 620, min(len(items), 14) * 28 + 120)
            hdr = tk.Frame(pop2, bg="#1E3A5F")
            hdr.pack(fill="x")
            tk.Label(hdr, text=f"SO: {so}", font=("Tahoma", 12, "bold"),
                     fg="white", bg="#1E3A5F").pack(side="left", padx=14, pady=10)
            tk.Label(hdr, text=f"ยอดรวม: {sales_val}", font=("Tahoma", 11),
                     fg="#93C5FD", bg="#1E3A5F").pack(side="right", padx=14, pady=10)
            tk.Label(hdr, text=f" {temp_val} ", font=("Tahoma", 11, "bold"),
                     fg="white", bg=temp_bg).pack(side="right", padx=(4, 8), pady=10)
            tbl = tk.Frame(pop2, bg="white")
            tbl.pack(fill="both", expand=True, padx=12, pady=8)
            prod_cols = ("รายการสินค้า", "จำนวน", "ราคา/เส้น")
            t = ttk2.Treeview(tbl, columns=prod_cols, show="headings", height=min(len(items), 14))
            t.heading("รายการสินค้า", text="รายการสินค้า", anchor="w")
            t.heading("จำนวน",        text="จำนวน",        anchor="center")
            t.heading("ราคา/เส้น",    text="ราคา/เส้น",    anchor="center")
            t.column("รายการสินค้า", width=380, anchor="w")
            t.column("จำนวน",        width=80,  anchor="center")
            t.column("ราคา/เส้น",    width=110, anchor="center")
            for i, (name, qty, price) in enumerate(items):
                t.insert("", "end", values=(name, qty, price),
                         tags=("odd" if i % 2 == 0 else "even",))
            t.tag_configure("odd",  background="#F8FAFC")
            t.tag_configure("even", background="#FFFFFF")
            t.pack(fill="both", expand=True)

        tree.bind("<Double-1>", _on_pending_dblclick)

        # ── ปุ่มปิดงาน ──────────────────────────────────────────────────────
        btn_frame = CTkFrame(pop, fg_color="transparent")
        btn_frame.pack(fill="x", padx=12, pady=(0, 12))

        def _close_selected():
            sel = tree.selection()
            if not sel:
                from tkinter import messagebox
                messagebox.showinfo("ปิดงาน", "กรุณาเลือกรายการก่อน", parent=pop)
                return
            so_list_close = [iid_to_so[iid] for iid in sel if iid in iid_to_so]
            if not so_list_close:
                return
            from tkinter import messagebox
            if not messagebox.askyesno(
                "ยืนยันปิดงาน",
                f"ปิดงาน {len(so_list_close)} รายการ?\n\n" +
                "\n".join(so_list_close[:10]) + ("\n..." if len(so_list_close) > 10 else ""),
                parent=pop
            ):
                return
            try:
                from datetime import datetime as _dt3
                _now2 = _dt3.now()
                conn2 = self.app.get_connection()
                try:
                    cur2 = conn2.cursor()
                    ph2 = ",".join(["%s"] * len(so_list_close))
                    cur2.execute(f"""
                        UPDATE sla_benchmark
                        SET copied_at = %s
                        WHERE so_number IN ({ph2}) AND copied_at IS NULL
                    """, [_now2] + so_list_close)
                    # SO ที่ "ยังไม่เคยเริ่มทำ" ไม่มีแถวใน sla_benchmark เลย → UPDATE ข้างบนไม่โดน
                    # ต้อง INSERT แถวใหม่ให้ (started_at/copied_at = ตอนนี้) ไม่งั้นจะโผล่ค้างซ้ำอีก
                    cur2.execute(f"""
                        SELECT so_number FROM sla_benchmark WHERE so_number IN ({ph2})
                    """, so_list_close)
                    _existing = {r[0] for r in cur2.fetchall()}
                    _never_started = [so for so in so_list_close if so not in _existing]
                    for so in _never_started:
                        _pu = next((iid_to_pu[iid] for iid in sel
                                    if iid_to_so.get(iid) == so), "HR") or "HR"
                        cur2.execute("""
                            INSERT INTO sla_benchmark (so_number, user_key, started_at, copied_at)
                            VALUES (%s, %s, %s, %s)
                        """, (so, _pu, _now2, _now2))
                    conn2.commit()
                finally:
                    self.app.release_connection(conn2)
                for iid in sel:
                    tree.delete(iid)
                    iid_to_so.pop(iid, None)
                _count["n"] -= len(so_list_close)
                count_lbl.configure(text=f"⏳  งานค้างทั้งหมด {_count['n']} รายการ")
            except Exception as e:
                from tkinter import messagebox
                messagebox.showerror("Error", str(e), parent=pop)

        def _select_all_tree():
            tree.selection_set(tree.get_children())

        CTkButton(btn_frame, text="เลือกทั้งหมด",
                  width=120, height=32, font=CTkFont(size=12),
                  fg_color="#6B7280", hover_color="#4B5563",
                  command=_select_all_tree).pack(side="left", padx=(0, 6))
        CTkButton(btn_frame, text="✅ ปิดงานที่เลือก",
                  width=150, height=32, font=CTkFont(size=12, weight="bold"),
                  fg_color="#059669", hover_color="#047857",
                  command=_close_selected).pack(side="left")
        CTkLabel(btn_frame, text="(Ctrl+Click หรือ Shift+Click เพื่อเลือกหลายรายการ)",
                 font=CTkFont(size=11), text_color="#6B7280").pack(side="left", padx=12)

    def _export_excel(self):
        """Export ข้อมูล SLA ที่กำลังแสดงอยู่เป็นไฟล์ Excel"""
        from tkinter import filedialog, messagebox
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        from datetime import datetime as _dt

        rows = getattr(self, '_export_rows', [])
        if not rows:
            messagebox.showwarning("ไม่มีข้อมูล", "ยังไม่มีข้อมูล SLA ที่จะ Export\nกรุณาโหลดข้อมูลก่อน", parent=self)
            return

        default_name = f"SLA_Report_{_dt.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=default_name,
            title="บันทึกไฟล์ Excel",
            parent=self
        )
        if not save_path:
            return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "SLA Report"

            # ── สีธีม ─────────────────────────────────────────────
            HDR_BG   = "1E3A5F"
            HDR_FG   = "FFFFFF"
            FAST_BG  = "DCFCE7"; FAST_FG  = "166534"
            MED_BG   = "FEF9C3"; MED_FG   = "854D0E"
            SLOW_BG  = "FECACA"; SLOW_FG  = "991B1B"
            PEND_BG  = "E2E8F0"; PEND_FG  = "374151"
            ROW_NORM = "FFFFFF"

            thin   = Side(style="thin", color="CBD5E1")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            # ── Header ────────────────────────────────────────────
            headers = [c[0] for c in self.COLS]
            col_widths_map = {c[0]: max(c[1] // 7, 10) for c in self.COLS}
            col_widths_map["Sum of ราคาขาย"] = 20

            for ci, h in enumerate(headers, start=1):
                cell = ws.cell(row=1, column=ci, value=h)
                cell.font      = Font(bold=True, color=HDR_FG, size=11)
                cell.fill      = PatternFill("solid", fgColor=HDR_BG)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border    = border
                ws.column_dimensions[get_column_letter(ci)].width = col_widths_map.get(h, 12)
            ws.row_dimensions[1].height = 28

            # ── Data rows ─────────────────────────────────────────
            sla_col_idx  = headers.index("ผล SLA") + 1        # 1-based
            sales_col_idx = headers.index("Sum of ราคาขาย") + 1  # 1-based

            for ri, row_data in enumerate(rows, start=2):
                sla_val = str(row_data[sla_col_idx - 1]) if len(row_data) >= sla_col_idx else ""
                if "รวดเร็ว" in sla_val:
                    bg, fg = FAST_BG, FAST_FG
                elif "ปานกลาง" in sla_val:
                    bg, fg = MED_BG, MED_FG
                elif "ช้า" in sla_val:
                    bg, fg = SLOW_BG, SLOW_FG
                elif "ดำเนินการ" in sla_val:
                    bg, fg = PEND_BG, PEND_FG
                else:
                    bg, fg = ROW_NORM, "000000"

                fill = PatternFill("solid", fgColor=bg)
                for ci, val in enumerate(row_data, start=1):
                    if ci == sales_col_idx:
                        # แปลง "฿44,045.00" กลับเป็นตัวเลขจริง เพื่อให้ SUM ท้ายชีทคำนวณได้
                        num_str = str(val or "").replace("฿", "").replace(",", "").strip()
                        try:
                            cell = ws.cell(row=ri, column=ci, value=float(num_str))
                            cell.number_format = '"฿"#,##0.00'
                        except ValueError:
                            cell = ws.cell(row=ri, column=ci, value=0)
                            cell.number_format = '"฿"#,##0.00'
                    else:
                        cell = ws.cell(row=ri, column=ci, value=str(val) if val is not None else "")
                    cell.fill      = fill
                    cell.font      = Font(color=fg)
                    cell.border    = border
                    cell.alignment = Alignment(vertical="center",
                                               wrap_text=(ci == len(headers)))

            # ── แถวรวม (SUM) ท้ายตาราง ──────────────────────────
            total_row = len(rows) + 2
            sales_col_letter = get_column_letter(sales_col_idx)
            label_cell = ws.cell(row=total_row, column=sales_col_idx - 1, value="รวมทั้งหมด")
            label_cell.font = Font(bold=True)
            label_cell.border = border
            sum_cell = ws.cell(row=total_row, column=sales_col_idx,
                                value=f"=SUM({sales_col_letter}2:{sales_col_letter}{total_row - 1})")
            sum_cell.font = Font(bold=True)
            sum_cell.number_format = '"฿"#,##0.00'
            sum_cell.border = border
            sum_cell.fill = PatternFill("solid", fgColor="F1F5F9")

            # ── Filter info ───────────────────────────────────────
            ws_info = wb.create_sheet("Filter")
            ws_info.append(["Export เมื่อ", _dt.now().strftime("%d/%m/%Y %H:%M:%S")])
            ws_info.append(["จำนวนแถว", len(rows)])
            ws_info.append(["ตั้งแต่", self._date_from_var.get()])
            ws_info.append(["ถึง",     self._date_to_var.get()])
            ws_info.append(["PU",    self._user_var.get()])
            ws_info.append(["Sale",  self._sale_var.get()])
            ws_info.append(["Temp",  self._temp_var.get()])
            for cell in ws_info["A"]:
                cell.font = Font(bold=True)

            ws.freeze_panes = "A2"
            wb.save(save_path)

            messagebox.showinfo(
                "Export สำเร็จ",
                f"✅ Export {len(rows):,} แถว เรียบร้อยแล้ว\n\n{save_path}",
                parent=self
            )
        except Exception as e:
            messagebox.showerror("Export ผิดพลาด", f"ไม่สามารถ Export ได้:\n{e}", parent=self)
            import traceback; traceback.print_exc()

    def _show_holidays(self):
        """Popup แสดงวันหยุดจาก company_holidays"""
        import tkinter as tk
        from customtkinter import CTkToplevel, CTkLabel, CTkFont, CTkButton, CTkFrame
        from tkinter import ttk

        pop = CTkToplevel(self)
        pop.title("📅 วันหยุดบริษัท")
        pop.resizable(False, True)
        pop.grab_set()
        pop.update_idletasks()
        w, h = 420, 500
        px = self.winfo_rootx() + (self.winfo_width()  - w) // 2
        py = self.winfo_rooty() + (self.winfo_height() - h) // 2
        pop.geometry(f"{w}x{h}+{px}+{py}")
        pop.grid_columnconfigure(0, weight=1)
        pop.grid_rowconfigure(1, weight=1)

        # Header
        hdr = CTkFrame(pop, fg_color="#7C3AED", corner_radius=0)
        hdr.grid(row=0, column=0, sticky="ew")
        CTkLabel(hdr, text="📅  วันหยุดบริษัท (company_holidays)",
                 font=CTkFont(size=13, weight="bold"),
                 text_color="white").pack(padx=16, pady=10, anchor="w")

        # Treeview
        frame = CTkFrame(pop, fg_color="white", corner_radius=0)
        frame.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)

        tree = ttk.Treeview(frame, columns=("date", "desc"), show="headings")
        tree.heading("date", text="วันที่")
        tree.heading("desc", text="รายละเอียด")
        tree.column("date", width=120, anchor="center")
        tree.column("desc", width=260, anchor="w")

        style = ttk.Style()
        style.configure("Treeview",         font=("Tahoma", 11), rowheight=26)
        style.configure("Treeview.Heading", font=("Tahoma", 11, "bold"))
        tree.tag_configure("odd",  background="#F8FAFC")
        tree.tag_configure("even", background="white")

        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        # โหลดข้อมูล
        conn = None
        count = 0
        try:
            conn = self.app.get_connection()
            cur = conn.cursor()
            cur.execute("""
                SELECT holiday_date, description
                FROM company_holidays
                ORDER BY holiday_date
            """)
            rows = cur.fetchall()
            for i, (hdate, desc) in enumerate(rows):
                tag = "odd" if i % 2 == 0 else "even"
                if hasattr(hdate, "strftime"):
                    date_str = hdate.strftime("%d/%m/") + str(hdate.year + 543)
                else:
                    date_str = str(hdate)
                tree.insert("", "end", values=(date_str, desc or "-"), tags=(tag,))
            count = len(rows)
        except Exception as e:
            tree.insert("", "end", values=("❌ Error", str(e)))
        finally:
            if conn:
                self.app.release_connection(conn)

        # Footer
        foot = CTkFrame(pop, fg_color="#F1F5F9", corner_radius=0)
        foot.grid(row=2, column=0, sticky="ew")
        CTkLabel(foot, text=f"รวม {count} วันหยุด",
                 font=CTkFont(size=11), text_color="#64748B").pack(side="left", padx=12, pady=8)
        CTkButton(foot, text="ปิด", width=80, height=30,
                  fg_color="#6B7280", hover_color="#4B5563",
                  command=pop.destroy).pack(side="right", padx=12, pady=8)
