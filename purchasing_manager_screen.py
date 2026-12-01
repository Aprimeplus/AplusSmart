# purchasing_manager_screen.py (ฉบับปรับปรุง เพิ่มแท็บ Master Edit)

import tkinter as tk
from tkinter import ttk
from customtkinter import (CTkFrame, CTkLabel, CTkFont, CTkButton,
                           CTkScrollableFrame, CTkInputDialog, CTkToplevel, CTkCheckBox, CTkEntry,
                           CTkOptionMenu, CTkTabview) # <-- เพิ่ม CTkTabview
from tkinter import messagebox
import pandas as pd
from paid_lock import LOCK_MSG
from datetime import datetime
import psycopg2.errors
import psycopg2.extras
import json
import traceback
import matplotlib
matplotlib.use('TkAgg')
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.ticker import MaxNLocator
from sqlalchemy import create_engine
from export_utils import export_approved_pos_to_excel
from pdf_utils import export_approved_pos_to_pdf
from po_selection_dialog import POSelectionDialog
from hr_windows import SOPopupWindow
from history_windows import PurchaseDetailWindow, PurchaseHistoryWindow , CancelledHistoryWindow
from purchasing_screen import PurchasingScreen # <-- Import หน้าจอของ PU เข้ามา
from reject_history import RejectionHistoryWindow
from super_supplier_list import SuperSupplierTab   # <-- Demo Tab
from markup_guide_screen import MarkupGuideTab     # <-- Markup Guide (T1-T5 ต่อ SKU)


from post_verify_alerts import SALES_SIDE_STATUSES
class RejectionReasonDialog(CTkToplevel):
    def __init__(self, master):
        super().__init__(master)
        self.master = master; self.title("ระบุเหตุผลที่ปฏิเสธ"); self.geometry("500x600")
        self.reasons_list = ["ลงสเปคสินค้าผิด SO", "ลงเสปคสินค้าผิด PO", "ลงราคาต้นทุนผิด PO", "ลงราคาขายผิด SO", "ไม่แยกค่ารถ/ราคาผิด SO", "ไม่แยกค่ารถ/ราคาผิด PO", "รายการต้นทุนไม่ครบ PO", "ค่าตัด/เจาะ ตกหล่น", "ค่าของแถม ตกหล่น"]
        self.checkbox_vars = []; self._reason_string = None
        self.grid_columnconfigure(0, weight=1); self.grid_rowconfigure(1, weight=1)
        CTkLabel(self, text="กรุณาเลือกเหตุผลที่ปฏิเสธ (เลือกได้มากกว่า 1 ข้อ)", font=CTkFont(size=16, weight="bold")).grid(row=0, column=0, padx=20, pady=10)
        scroll_frame = CTkScrollableFrame(self); scroll_frame.grid(row=1, column=0, padx=15, pady=5, sticky="nsew")
        for reason in self.reasons_list:
            var = tk.StringVar(value="0"); cb = CTkCheckBox(scroll_frame, text=reason, variable=var, font=CTkFont(size=14)); cb.pack(pady=5, padx=10, anchor="w"); self.checkbox_vars.append((var, reason))
        other_frame = CTkFrame(self, fg_color="transparent"); other_frame.grid(row=2, column=0, padx=20, pady=5, sticky="ew"); other_frame.grid_columnconfigure(1, weight=1)
        CTkLabel(other_frame, text="อื่นๆ:", font=CTkFont(size=14, weight="bold")).grid(row=0, column=0, padx=(0,5)); self.other_reason_entry = CTkEntry(other_frame); self.other_reason_entry.grid(row=0, column=1, sticky="ew")
        button_frame = CTkFrame(self, fg_color="transparent"); button_frame.grid(row=3, column=0, padx=20, pady=10)
        CTkButton(button_frame, text="ยกเลิก", command=self.destroy).pack(side="right", padx=5); CTkButton(button_frame, text="ตกลง", command=self._on_confirm).pack(side="right", padx=5)
        self.transient(master); self.grab_set()

    def _on_confirm(self):
        selected_reasons = [reason_text for var, reason_text in self.checkbox_vars if var.get() == "1"]
        other_text = self.other_reason_entry.get().strip()
        if other_text: selected_reasons.append(f"อื่นๆ: {other_text}")
        if not selected_reasons: messagebox.showwarning("ข้อมูลไม่ครบถ้วน", "กรุณาเลือกเหตุผลอย่างน้อย 1 ข้อ", parent=self); return
        self._reason_string = ", ".join(selected_reasons); self.destroy()

class ReopenPOWindow(CTkToplevel):
    def __init__(self, master):
        super().__init__(master)
        self.app_container = master.app_container
        self.user_key = master.user_key
        self.title("ดึงงาน PO กลับมาแก้ไข (Re-open PO)")
        self.geometry("900x600")
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self.all_pos_df = None

        search_frame = CTkFrame(self, fg_color="transparent")
        search_frame.grid(row=0, column=0, sticky="ew", padx=15, pady=(15, 5))
        self.search_entry = CTkEntry(search_frame, placeholder_text="ค้นหาจากเลขที่ PO, SO, หรือชื่อซัพพลายเออร์...")
        self.search_entry.pack(fill="x", expand=True)
        self.search_entry.bind("<KeyRelease>", self._filter_po_list)

        self.main_frame = CTkScrollableFrame(self, label_text="รายการ PO ที่สามารถดึงกลับมาแก้ไขได้")
        self.main_frame.grid(row=1, column=0, padx=15, pady=(5, 15), sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=1)

        self._load_reopenable_pos()
        self.transient(master)
        self.grab_set()

    def _load_reopenable_pos(self):
        conn = None
        try:
            conn = self.app_container.get_connection()
            query = """
                SELECT
                    po.id AS po_id,
                    po.po_number,
                    po.so_number,
                    po.supplier_name,
                    po.user_key AS po_creator_key,
                    po.timestamp
                FROM
                    purchase_orders po
                JOIN
                    commissions c ON po.so_number = c.so_number
                WHERE
                    c.status = 'Pending Sale Manager Approval'
                    AND (po.approver_manager1_key = %s OR po.approver_manager2_key = %s)
                    AND po.status = 'Approved'
                ORDER BY
                    po.timestamp DESC;
            """
            self.all_pos_df = pd.read_sql_query(query, self.app_container.pg_engine, params=(self.user_key, self.user_key))
            self._populate_po_list(self.all_pos_df)
        except Exception as e:
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการโหลด PO: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

    def _populate_po_list(self, df_to_show):
        for widget in self.main_frame.winfo_children():
            widget.destroy()

        if df_to_show.empty:
            CTkLabel(self.main_frame, text="ไม่พบข้อมูล PO ที่ตรงกับเงื่อนไข", text_color="gray50").pack(pady=20)
            return

        for _, po_data in df_to_show.iterrows():
            card = CTkFrame(self.main_frame, border_width=1)
            card.pack(fill="x", padx=10, pady=5)
            
            info_text = f"PO: {po_data['po_number']} | SO: {po_data['so_number']} | Supplier: {po_data['supplier_name']}"
            
            CTkLabel(card, text=info_text).pack(side="left", padx=15, pady=10)

            # <<< START: เพิ่ม Frame สำหรับจัดวางปุ่ม และเพิ่มปุ่ม "แก้ไข" >>>
            action_frame = CTkFrame(card, fg_color="transparent")
            action_frame.pack(side="right", padx=15, pady=10)

            # --- ปุ่มใหม่สำหรับ "แก้ไข" โดยตรง ---
            edit_button = CTkButton(
                action_frame,
                text="แก้ไข",
                fg_color="#3B82F6", # สีน้ำเงิน
                hover_color="#2563EB",
                command=lambda p_id=po_data['po_id']: self.app_container.show_purchase_detail_window(
                    purchase_id=int(p_id),
                    on_save_callback=self._load_reopenable_pos # สั่งให้หน้านี้ Refresh ตัวเองหลังบันทึก
                )
            )
            edit_button.pack(side="left", padx=(0, 5))

            # --- ปุ่มเดิมสำหรับ "ดึง PO กลับ" ---
            reopen_button = CTkButton(
                action_frame, 
                text="ดึง PO กลับ", # ปรับข้อความให้สั้นลง
                fg_color="#F97316", 
                hover_color="#EA580C", 
                command=lambda data=po_data.to_dict(): self._reopen_po(data))
            reopen_button.pack(side="left")

    def _filter_po_list(self, event=None):
        search_term = self.search_entry.get().lower().strip()
        if not search_term:
            filtered_df = self.all_pos_df
        else:
            if self.all_pos_df is not None:
                filtered_df = self.all_pos_df[
                    self.all_pos_df['po_number'].str.lower().str.contains(search_term, na=False) |
                    self.all_pos_df['so_number'].str.lower().str.contains(search_term, na=False) |
                    self.all_pos_df['supplier_name'].str.lower().str.contains(search_term, na=False)
                ]
            else:
                filtered_df = pd.DataFrame()
        self._populate_po_list(filtered_df)

    def _reopen_po(self, po_data):
        po_id = po_data['po_id']
        po_number = po_data['po_number']
        so_number = po_data['so_number']
        po_creator_key = po_data['po_creator_key']

        if not messagebox.askyesno("ยืนยัน", f"คุณต้องการดึงงาน PO: {po_number} กลับมาใช่หรือไม่?\nPO ใบนี้จะถูกเปลี่ยนเป็น 'Draft' และส่งกลับไปให้ฝ่ายจัดซื้อ ({po_creator_key}) แก้ไข", icon="warning", parent=self): 
            return
        
        conn = None
        try:
            conn = self.app_container.get_connection()
            with conn.cursor() as cursor:
                cursor.execute("""
                    UPDATE purchase_orders 
                    SET status = 'Draft', approval_status = 'Draft',
                        approver_manager1_key = NULL, approval_date_manager1 = NULL,
                        approver_manager2_key = NULL, approval_date_manager2 = NULL
                    WHERE id = %s
                """, (po_id,))
                
                cursor.execute("""
                    UPDATE commissions 
                    SET status = 'PO In Progress' 
                    WHERE so_number = %s
                """, (so_number,))
                
                message_to_pu = f"PO: {po_number} ถูกดึงกลับมาเพื่อแก้ไขโดย Manager ({self.user_key})"
                cursor.execute("INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id) VALUES (%s, %s, FALSE, %s)", 
                               (po_creator_key, message_to_pu, po_id))
                
                cursor.execute("SELECT sale_key FROM sales_users WHERE role = 'Sales Manager' AND status = 'Active'")
                manager_keys = [row[0] for row in cursor.fetchall()]
                message_to_sm = f"SO: {so_number} ถูกดึงกลับไปให้ฝ่ายจัดซื้อแก้ไขโดย PU Manager"
                for key in manager_keys:
                    cursor.execute("INSERT INTO notifications (user_key_to_notify, message, is_read) VALUES (%s, %s, FALSE)", (key, message_to_sm))

            conn.commit()
            messagebox.showinfo("สำเร็จ", f"ดึงงาน PO: {po_number} กลับมาเรียบร้อยแล้ว", parent=self)
            self.master._load_pending_pos() 
            self._load_reopenable_pos()
        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการ Re-open PO: {e}", parent=self)
        finally:
            if conn: self.app_container.release_connection(conn)

class SOPendingDetailWindow(CTkToplevel):
    def __init__(self, master, so_number):
        super().__init__(master)
        self.app_container = master.app_container; self.so_number = so_number; self.df = None
        self.title(f"สรุปรายการสินค้าทั้งหมดสำหรับ SO: {self.so_number} (ดับเบิลคลิกเพื่อดู PO ต้นทาง)")
        self.grid_columnconfigure(0, weight=1); self.grid_rowconfigure(1, weight=1)
        header_frame = CTkFrame(self, fg_color="transparent"); header_frame.grid(row=0, column=0, sticky="ew", padx=15, pady=(10,5))
        CTkLabel(header_frame, text=f"รายการสินค้าทั้งหมดของ SO: {self.so_number} (ดับเบิลคลิกเพื่อดู PO ต้นทาง)", font=CTkFont(size=16, weight="bold")).pack(side="left")
        CTkButton(header_frame, text="Refresh", command=self._load_and_display_table, width=100).pack(side="right")
        self.tree_frame = CTkFrame(self); self.tree_frame.grid(row=1, column=0, padx=15, pady=(5, 15), sticky="nsew")
        self.tree_frame.grid_columnconfigure(0, weight=1); self.tree_frame.grid_rowconfigure(0, weight=1)
        self._load_and_display_table(); self.transient(master); self.grab_set()
        self.update_idletasks()
        root = master.winfo_toplevel()
        w, h = 1200, 800
        rx = root.winfo_x() + (root.winfo_width()  - w) // 2
        ry = root.winfo_y() + (root.winfo_height() - h) // 2
        self.geometry(f"{w}x{h}+{rx}+{ry}")

    def _load_and_display_table(self):
        for widget in self.tree_frame.winfo_children(): widget.destroy()
        try:
            # [แก้ไข] เพิ่ม item.product_code และ item.warehouse ใน SELECT
            query = """
                SELECT
                    po.id as po_id, item.id as item_id,
                    po.po_number, po.supplier_name,
                    item.product_code, item.product_name, item.warehouse,
                    COALESCE(item.status, 'Stock') as item_status,
                    item.quantity, item.unit_price,
                    COALESCE(item.discount_value, 0) as discount_value,
                    COALESCE(item.discount_type, '') as discount_type,
                    item.total_price
                FROM purchase_orders po
                JOIN purchase_order_items item ON po.id = item.purchase_order_id
                WHERE po.so_number = %s
                  AND po.approval_status IN ('Pending Mgr 1', 'Pending Mgr 2', 'Pending Director')
                ORDER BY po.id, item.id;
            """
            self.df = pd.read_sql_query(query, self.app_container.pg_engine, params=(self.so_number,))
            if self.df.empty:
                CTkLabel(self.tree_frame, text="ไม่พบรายการสินค้าที่รออนุมัติสำหรับ SO นี้", text_color="gray50").pack(pady=20)
                self.after(1500, self.destroy); return
            self._create_table_view()
        except Exception as e: messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการโหลดรายละเอียด: {e}", parent=self)
            
    def _create_table_view(self):
        style = ttk.Style(self); style.theme_use("default"); style.configure("Treeview.Heading", font=('Roboto', 14, 'bold')); style.configure("Treeview", rowheight=28, font=('Roboto', 12))
        
        # [แก้ไข 1] เพิ่มชื่อคอลัมน์ 'Code' และ 'Warehouse'
        columns = ['เลขที่ PO', 'ซัพพลายเออร์', 'รหัสสินค้า', 'ชื่อสินค้า', 'คลัง', 'Stock/Trade', 'จำนวน', 'ราคา/หน่วย', 'ส่วนลด', 'ราคารวม']

        tree = ttk.Treeview(self.tree_frame, columns=columns, show='headings')
        tree.tag_configure("stock", background="#DBEAFE", foreground="#1E40AF")   # Stock — ฟ้า
        tree.tag_configure("trade", background="#FEF9C3", foreground="#854D0E")   # Trade — เหลือง

        for col in columns:
            width = 120
            anchor = 'w'
            if col == 'ชื่อสินค้า':      width = 250
            elif col == 'ซัพพลายเออร์': width = 180
            elif col == 'เลขที่ PO':     width = 130
            elif col == 'รหัสสินค้า':   width = 100
            elif col == 'คลัง':          width = 80;  anchor = 'center'
            elif col == 'Stock/Trade':   width = 85;  anchor = 'center'
            elif col == 'ส่วนลด':        width = 80;  anchor = 'e'
            elif col in ['จำนวน', 'ราคา/หน่วย', 'ราคารวม']: anchor = 'e'
            tree.heading(col, text=col)
            tree.column(col, width=width, anchor=anchor)

        for _, row in self.df.iterrows():
            item_status = str(row.get('item_status', 'Stock') or 'Stock')
            tag = "trade" if item_status == "Trade" else "stock"
            values = (
                row['po_number'],
                row['supplier_name'],
                row['product_code'],
                row['product_name'],
                row['warehouse'],
                item_status,
                f"{row['quantity']:,.2f}",
                f"{row['unit_price']:,.2f}",
                f"{row['discount_value']:,.2f} {row['discount_type']}".strip(),
                f"{row['total_price']:,.2f}"
            )
            unique_iid = f"{row['po_id']}-{row['item_id']}"
            tree.insert('', 'end', values=values, iid=unique_iid, tags=(tag,))
            
        v_scroll = ttk.Scrollbar(self.tree_frame, orient="vertical", command=tree.yview); tree.configure(yscrollcommand=v_scroll.set)
        tree.grid(row=0, column=0, sticky="nsew"); v_scroll.grid(row=0, column=1, sticky="ns")
        tree.bind("<Double-1>", self._on_po_double_click)

    def _on_po_double_click(self, event):
        iid_to_view = event.widget.focus()
        if not iid_to_view: return
        po_id_to_view = str(iid_to_view).split('-')[0]
        self.app_container.show_purchase_detail_window(po_id_to_view)

class PurchasingManagerScreen(CTkFrame):
    def __init__(self, master, app_container, user_key=None, user_name=None, user_role=None):
        super().__init__(master, corner_radius=0, fg_color=app_container.THEME["purchasing"]["bg"])
        self.app_container = app_container
        self.user_key = user_key
        self.user_name = user_name
        self.user_role = user_role
        self.theme = self.app_container.THEME["purchasing"]
        self.header_font = CTkFont(size=16, weight="bold")
        self.dropdown_style = {
            "fg_color": "white", "text_color": "black",
            "button_color": self.theme.get("primary", "#3B82F6"),
            "button_hover_color": self.theme.get("header", "#2563EB")
        }
        self.pg_engine = self.app_container.pg_engine
        self.all_pending_df = pd.DataFrame()
        self.so_cards = {}
        self.po_cards = {}
        
        self.current_page = 0
        self.rows_per_page = 15
        self._debounce_job = None
        
        self.rejection_chart_canvas, self.polling_job_id, self.so_detail_window, self.reopen_window = None, None, None, None
        self._so_create_string_vars()
        
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._create_header()

        self.tab_view = CTkTabview(self, corner_radius=10, border_width=1)
        self.tab_view.grid(row=1, column=0, padx=20, pady=10, sticky="nsew")

        self.manager_view_tab = self.tab_view.add("ภาพรวมและอนุมัติ (Manager View)")
        self.staff_view_tab = self.tab_view.add("สร้าง/แก้ไข PO (Staff View)")
        
        # --- START: เพิ่มแท็บ Master Edit ---
        self.master_edit_tab = self.tab_view.add("ค้นหา & ตีกลับ (Master Edit)")
        self.master_edit_tab.grid_columnconfigure(0, weight=1)
        self.master_edit_tab.grid_rowconfigure(1, weight=1)
        # --- END ---

        # --- START: เพิ่มแท็บ Super Supplier List ---
        self.ssl_tab = self.tab_view.add("Super Supplier List")
        self.ssl_tab.grid_columnconfigure(0, weight=1)
        self.ssl_tab.grid_rowconfigure(0, weight=1)
        # --- END ---


        # --- Rejection Dashboard Tab ---
        self.rejection_dashboard_tab = self.tab_view.add("📊 สถิติการตีกลับ")
        self.rejection_dashboard_tab.grid_columnconfigure(0, weight=1)
        self.rejection_dashboard_tab.grid_rowconfigure(1, weight=1)

        # --- SLA Tab ---
        self.sla_tab = self.tab_view.add("⏱ SLA")
        self.sla_tab.grid_columnconfigure(0, weight=1)
        self.sla_tab.grid_rowconfigure(0, weight=1)

        # --- Markup Guide Tab (T1-T5 ต่อ SKU) — ผู้จัดการฝ่ายจัดซื้อแก้ไขได้ ---
        self.markup_guide_tab = self.tab_view.add("Markup Guide")
        self.markup_guide_tab.grid_columnconfigure(0, weight=1)
        self.markup_guide_tab.grid_rowconfigure(0, weight=1)
        MarkupGuideTab(self.markup_guide_tab, app_container=self.app_container,
                        user_role=self.user_role, user_key=self.user_key).grid(
            row=0, column=0, sticky="nsew")

        self.manager_view_tab.grid_columnconfigure(0, weight=1)
        self.manager_view_tab.grid_rowconfigure(0, minsize=280)  # chart row ต้องสูงพอ
        self.manager_view_tab.grid_rowconfigure(1, weight=1)

        self._create_dashboard_view(parent_tab=self.manager_view_tab)
        self._create_pending_list_view(parent_tab=self.manager_view_tab)
        
        # --- START: เพิ่มการเรียกใช้ฟังก์ชันสร้างแท็บใหม่ ---
        self._create_master_edit_tab(self.master_edit_tab)
        # --- END ---

        # --- START: Mount SuperSupplierTab ---
        self.super_supplier_frame = SuperSupplierTab(
            master=self.ssl_tab,
            app_container=self.app_container,
            current_user=self.user_key or "USER_DEMO",
        )
        self.super_supplier_frame.grid(row=0, column=0, sticky="nsew")
        # --- END ---

        
        # +++ START: แก้ไขการสร้าง PurchasingScreen ตรงนี้ +++
        self.purchasing_staff_screen = PurchasingScreen(
            master=self.staff_view_tab,
            app_container=self.app_container, # <-- ส่ง app_container เข้าไปโดยตรง
            user_key=self.user_key,
            user_name=self.user_name,
            user_role=self.user_role
        )
        self.purchasing_staff_screen.pack(fill="both", expand=True)
        # +++ END +++

        self._create_rejection_dashboard_tab(self.rejection_dashboard_tab)

        # Mount SLA Dashboard
        from purchasing_screen import SLADashboard
        SLADashboard(self.sla_tab, self.app_container).grid(row=0, column=0, sticky="nsew")

        self._load_data()
        self._start_polling()
        self.bind("<Destroy>", self._on_destroy)

        # Hook tab-change → show/hide header buttons (wrap original command, don't replace it)
        try:
            original_cmd = self.tab_view._segmented_button.cget("command")
            def _combined_tab_cmd(tab_name, _orig=original_cmd, _self=self):
                if _orig:
                    _orig(tab_name)
                _self._on_tab_changed(tab_name)
            self.tab_view._segmented_button.configure(command=_combined_tab_cmd)
        except Exception:
            pass
    
    # --- START: เพิ่ม 6 ฟังก์ชันใหม่สำหรับแท็บ Master Edit ---
    
    def _open_transport_log_viewer_mp(self):
        """เปิดหน้าต่างดู Log ค่าขนส่ง (สำหรับ Manager ดูได้ทุกคน)"""
        try:
            from history_windows import TransportLogViewer
            # เรียกใช้โดยไม่ filter user_key (Logic นี้ต้องไปแก้ใน TransportLogViewer ด้วย ถ้าเดิมมัน Lock ไว้)
            TransportLogViewer(self, self.app_container) 
        except Exception as e:
             messagebox.showerror("Error", f"ไม่สามารถเปิดหน้าต่าง Log ได้: {e}")

    def _cancel_so_logic(self, so_number, reason):
        """Logic การยกเลิก SO + PO + Noti + Log"""
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                # 1. ดึงข้อมูล SO เพื่อหาเจ้าของ (Sale Key)
                cursor.execute("SELECT id, sale_key FROM commissions WHERE so_number = %s", (so_number,))
                result = cursor.fetchone()
                if not result:
                    messagebox.showerror("Error", "ไม่พบ SO นี้ในระบบ")
                    return
                so_id, sale_key = result

                # 2. อัปเดต SO เป็น Cancelled (และปิด Active ไม่ให้คำนวณคอมฯ)
                # เพิ่ม rejection_reason เพื่อเก็บสาเหตุ
                cursor.execute("""
                    UPDATE commissions 
                    SET status = 'Cancelled', 
                        is_active = 0, 
                        rejection_reason = %s 
                    WHERE so_number = %s
                """, (f"ยกเลิกโดย {self.user_role}: {reason}", so_number))

                # 3. อัปเดต PO ที่เกี่ยวข้องทั้งหมดเป็น Cancelled
                cursor.execute("""
                    UPDATE purchase_orders 
                    SET status = 'Cancelled', 
                        approval_status = 'Cancelled' 
                    WHERE so_number = %s
                """, (so_number,))

                # 4. ส่ง Notification หาเจ้าของ SO
                noti_msg = f"SO: {so_number} ถูกยกเลิกโดย {self.user_role}\nสาเหตุ: {reason}\n(รายการนี้จะไม่ถูกนำไปคิดค่าคอมมิชชั่น)"
                cursor.execute("""
                    INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id, timestamp)
                    VALUES (%s, %s, FALSE, %s, NOW())
                """, (sale_key, noti_msg, so_id))

                # 5. บันทึก Audit Log
                import json
                log_data = json.dumps({"reason": reason, "cancelled_by": self.user_role})
                cursor.execute("""
                    INSERT INTO audit_log (action, table_name, record_id, user_info, changes, timestamp)
                    VALUES (%s, %s, %s, %s, %s, NOW())
                """, ('Cancel SO', 'commissions', so_id, self.user_name, log_data))

            conn.commit()
            messagebox.showinfo("สำเร็จ", f"ยกเลิก SO: {so_number} เรียบร้อยแล้ว")
            
            # TODO: Refresh หน้าจอหลังจากทำเสร็จ

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาด: {e}")
        finally:
            if conn: self.app_container.release_connection(conn)

    # วิธีเรียกใช้ (ผูกกับปุ่ม)
    def on_click_cancel_button(self):
        # สมมติได้ so_number มาจากการเลือกในตาราง
        selected_so = "SO-xxxx" 
        
        # เปิด Dialog
        from cancellation_dialog import CancellationReasonDialog
        CancellationReasonDialog(self, lambda reason: self._cancel_so_logic(selected_so, reason))

    def _create_master_edit_tab(self, parent_tab):
        """สร้าง UI สำหรับแท็บ Master Edit (คล้ายของ HR)"""
        parent_tab.grid_columnconfigure(0, weight=1)
        parent_tab.grid_rowconfigure(1, weight=1) # ให้แถวที่ 1 (ScrollFrame) ขยาย

        # --- Frame สำหรับฟิลเตอร์และการค้นหา ---
        search_frame = CTkFrame(parent_tab)
        search_frame.grid(row=0, column=0, padx=10, pady=10, sticky="ew")
        search_frame.grid_columnconfigure(0, weight=1)
        
        self.mp_master_search_entry = CTkEntry(search_frame, font=self.header_font, placeholder_text="กรอก SO หรือ PO ที่ต้องการค้นหา...")
        self.mp_master_search_entry.grid(row=0, column=0, padx=(10, 5), pady=10, sticky="ew")
        
        self.mp_master_search_entry.bind("<Return>", lambda event: self._mp_master_search())
        self.mp_master_search_entry.bind("<KP_Enter>", lambda event: self._mp_master_search())
        
        search_button = CTkButton(search_frame, text="ค้นหา", command=self._mp_master_search, width=100)
        search_button.grid(row=0, column=1, padx=5, pady=10)
        
        clear_button = CTkButton(search_frame, text="ล้างค่า", command=lambda: self.mp_master_search_entry.delete(0, 'end'), fg_color="gray", width=80)
        clear_button.grid(row=0, column=2, padx=5, pady=10)

        # --- Frame สำหรับแสดงผลลัพธ์ ---
        self.mp_master_results_frame = CTkScrollableFrame(parent_tab, label_text="ผลการค้นหา")
        self.mp_master_results_frame.grid(row=1, column=0, padx=10, pady=10, sticky="nsew")
        self.mp_master_results_frame.grid_columnconfigure(0, weight=1)

    def _open_rejection_history(self):
        try:
            RejectionHistoryWindow(master=self, app_container=self.app_container)
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถเปิดประวัติการตีกลับได้: {e}", parent=self)

    def _mp_master_search(self):
        """ค้นหา SO/PO ทั้งหมดจาก Keyword"""
        for widget in self.mp_master_results_frame.winfo_children():
            widget.destroy()
            
        keyword = self.mp_master_search_entry.get().strip().upper()
        if not keyword:
            return

        search_term = keyword
        if search_term.startswith("SO"): search_term = search_term[2:]
        elif search_term.startswith("PO"): search_term = search_term[2:]
        
        try:
            # ค้นหา SO (ดึงข้อมูลเซลส์และสถานะมาด้วย)
            so_query = """
                SELECT c.id, c.so_number, c.customer_name, c.sale_key, c.status, u.sale_name
                FROM commissions c
                LEFT JOIN sales_users u ON c.sale_key = u.sale_key
                WHERE c.so_number ILIKE %s AND c.is_active = 1
            """
            so_df = pd.read_sql_query(so_query, self.pg_engine, params=(f"%{search_term}%",))
            
            # ค้นหา PO (ดึงข้อมูลผู้สร้างและสถานะมาด้วย)
            po_query = """
                SELECT p.id, p.so_number, p.po_number, p.supplier_name, p.status, p.user_key
                FROM purchase_orders p 
                WHERE p.po_number ILIKE %s
            """
            po_df = pd.read_sql_query(po_query, self.pg_engine, params=(f"%{search_term}%",))

            if so_df.empty and po_df.empty:
                CTkLabel(self.mp_master_results_frame, text=f"ไม่พบข้อมูลสำหรับ '{keyword}'").pack(pady=20)
                return

            if not so_df.empty:
                CTkLabel(self.mp_master_results_frame, text="ผลการค้นหา: Sales Orders (SO)", font=self.header_font).pack(anchor="w", padx=10, pady=(10,0))
                for _, row in so_df.iterrows():
                    self._create_mp_so_card(self.mp_master_results_frame, row.to_dict())

            if not po_df.empty:
                CTkLabel(self.mp_master_results_frame, text="ผลการค้นหา: Purchase Orders (PO)", font=self.header_font).pack(anchor="w", padx=10, pady=(10,0))
                for _, row in po_df.iterrows():
                    self._create_mp_po_card(self.mp_master_results_frame, row.to_dict())

        except Exception as e:
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการค้นหา: {e}", parent=self)

    def _create_mp_so_card(self, parent, so_data):
        """สร้าง Card แสดงผลลัพธ์ SO (เวอร์ชันปรับปรุง: เพิ่มปุ่มตีกลับ SO)"""
        so_number = so_data['so_number']
        so_status = so_data.get('status', 'N/A')
        
        status_colors = {
            'Paid': '#D1FAE5', 'HR Verified': '#A7F3D0', 
            'PO Sent': '#67E8F9', 'Pending Sale Manager Approval': '#FDE047',
            'PO In Progress': '#FEF3C7', 'Draft': '#E5E7EB',
            'Rejected': '#FECACA', 'Cancelled': '#FECACA'
        }
        card_color = status_colors.get(so_status, "#F9FAFB")

        so_card = CTkFrame(parent, border_width=1, fg_color=card_color)
        so_card.pack(fill="x", padx=10, pady=5)
        
        info_text = f"SO: {so_number} | ลูกค้า: {so_data.get('customer_name','N/A')} | สถานะ: {so_status}"
        CTkLabel(so_card, text=info_text).pack(side="left", padx=10, pady=5)
        
        # --- START: เพิ่ม Frame สำหรับจัดวางปุ่ม ---
        action_frame = CTkFrame(so_card, fg_color="transparent")
        action_frame.pack(side="right", padx=10, pady=5)
        
        # ปุ่มสำหรับ SO "แก้ไข" (เหมือนเดิม)
        CTkButton(
            action_frame, 
            text="แก้ไข SO", 
            width=100, 
            command=lambda s=so_number: self._open_so_editor_for_mp(s)
        ).pack(side="left", padx=5)
        
        # --- START: เพิ่มปุ่ม "ตีกลับ SO ทั้งหมด" (ปุ่มใหม่) ---
        CTkButton(
            action_frame, 
            text="ตีกลับ SO ทั้งหมด", 
            width=140, 
            fg_color="#D32F2F", hover_color="#B71C1C", # สีแดง (อันตราย)
            command=lambda s_num=so_number: self._mp_master_revert_so(s_num)
        ).pack(side="left", padx=5)

    def _create_mp_po_card(self, parent, po_data):
        """สร้าง Card แสดงผลลัพธ์ PO"""
        po_id = int(po_data['id'])
        po_number = po_data['po_number']
        so_number = po_data['so_number']
        po_status = po_data.get('status', 'N/A')
        po_creator = po_data.get('user_key', 'N/A')
        
        status_colors = {
            'Approved': '#D1FAE5', 'Pending Approval': '#FEF3C7',
            'Draft': '#E5E7EB', 'Rejected': '#FECACA', 'Cancelled': '#FECACA'
        }
        card_color = status_colors.get(po_status, "#F9FAFB")

        po_card = CTkFrame(parent, border_width=1, fg_color=card_color)
        po_card.pack(fill="x", padx=10, pady=5)
        
        info_text = f"PO: {po_number} | SO: {so_number} | Supplier: {po_data.get('supplier_name','N/A')} | สถานะ: {po_status}"
        CTkLabel(po_card, text=info_text).pack(side="left", padx=10, pady=5)
        
        action_frame = CTkFrame(po_card, fg_color="transparent")
        action_frame.pack(side="right", padx=10, pady=5)

        # ปุ่ม "แก้ไข" (เปิดหน้าต่างแก้ไข PO)
        CTkButton(
            action_frame, 
            text="แก้ไข PO", 
            width=100, 
            command=lambda pid=po_id: self._view_details(pid)
        ).pack(side="left", padx=5)

        # ปุ่ม "ตีกลับ" (Revert)
        CTkButton(
            action_frame, 
            text="ตีกลับ (Revert)", 
            width=120, 
            fg_color="#F97316", hover_color="#EA580C",
            command=lambda pid=po_id, s_num=so_number, creator=po_creator: self._mp_master_revert_po(pid, s_num, creator)
        ).pack(side="left", padx=5)

    def _mp_master_revert_po(self, po_id, so_number, po_creator_key):
        """
        ฟังก์ชันสำหรับ "ตีกลับ" PO ที่เลือกให้กลับไปเป็น Draft
        """
        conn = None
        try:
            conn = self.app_container.get_connection()
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                # 1. ตรวจสอบสถานะ SO ก่อน
                cursor.execute("SELECT status, sale_key FROM commissions WHERE so_number = %s AND is_active = 1 LIMIT 1", (so_number,))
                so_record = cursor.fetchone()          
                so_status = so_record['status'] if so_record else 'N/A'
                so_sale_key = so_record['sale_key'] if so_record and 'sale_key' in so_record else None # <-- เพิ่มบรรทัดนี้
                if so_status == 'Paid':
                    messagebox.showwarning("ล็อก — ดูได้อย่างเดียว", LOCK_MSG, parent=self)
                    return
                print(f"--- DEBUG REVERT PO ---")
                print(f"SO: {so_number} | Status ที่ดึงได้: {so_status} | Sale Key ที่ดึงได้: {so_sale_key}")
                # ^^^^ สิ้นสุดส่วนที่เพิ่ม ^^^^
                                
                
                
                # 2. ตั้งค่าคำเตือน
                warning_message = ""
                if so_status in ('Paid', 'HR Verified'):
                    warning_message = (
                        f"\n\n!! คำเตือน !!\n"
                        f"SO ({so_number}) นี้ อยู่ในสถานะ '{so_status}' แล้ว\n"
                        "การตีกลับ PO อาจทำให้ข้อมูลค่าคอมมิชชั่นที่คำนวณไปแล้ว 'ผิดพลาด'\n"
                        "กรุณาประสานงานกับ HR ก่อนดำเนินการ"
                    )
                
                if not messagebox.askyesno(
                    "ยืนยันการตีกลับ (Revert)",
                    f"คุณต้องการตีกลับ PO ID: {po_id} ใช่หรือไม่?\n"
                    f"PO ใบนี้จะถูกเปลี่ยนเป็น 'Draft' และส่งกลับไปให้ฝ่ายจัดซื้อ ({po_creator_key}) แก้ไข"
                    f"{warning_message}",
                    icon="warning",
                    parent=self
                ):
                    return

                # 3. ดำเนินการตีกลับ (Revert)
                # 3.1 อัปเดต PO
                cursor.execute("""
                    UPDATE purchase_orders 
                    SET 
                        status = 'Draft', 
                        approval_status = 'Draft',
                        approver_manager1_key = NULL, approval_date_manager1 = NULL,
                        approver_manager2_key = NULL, approval_date_manager2 = NULL,
                        approver_director_key = NULL, approval_date_director = NULL,
                        last_modified_by = %s,
                        rejection_reason = %s
                    WHERE id = %s
                """, (self.user_key, f"Reverted by MP ({self.user_key}) at {datetime.now()}", po_id))

                # 3.2 อัปเดต SO (ถ้า SO ยังไม่ถูกจ่ายเงิน)
                if so_status not in ('Paid', 'HR Verified'):
                    cursor.execute("""
                        UPDATE commissions 
                        SET status = 'Draft'
                        WHERE so_number = %s AND is_active = 1
                    """, (so_number,))
                
                # 3.3 ส่ง Notification
                message_to_pu = f"PO ID: {po_id} ถูกตีกลับ (Revert) โดย Manager ({self.user_key}) กรุณาแก้ไขและส่งอนุมัติใหม่"
                cursor.execute(
                    "INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id) VALUES (%s, %s, FALSE, %s)", 
                    (po_creator_key, message_to_pu, po_id)
                )
                
                if so_sale_key:
                    message_to_sale = f"SO: {so_number} (จาก PO ID: {po_id}) ถูกตีกลับโดย Manager ({self.user_key}) กรุณาตรวจสอบและแก้ไข SO"
                    cursor.execute(
                        "INSERT INTO notifications (user_key_to_notify, message, is_read) VALUES (%s, %s, FALSE)", 
                        (so_sale_key, message_to_sale)
                    )
                 
                # 3.4 บันทึก Audit Log
                log_details = {'reverted_by': self.user_key, 'original_so_status': so_status}
                cursor.execute(
                    "INSERT INTO audit_log (action, table_name, record_id, user_info, changes, timestamp) VALUES (%s, %s, %s, %s, %s, %s)", 
                    ('PO Reverted', 'purchase_orders', po_id, self.user_key, json.dumps(log_details), datetime.now())
                )

            conn.commit()
            messagebox.showinfo("สำเร็จ", f"ตีกลับ PO ID: {po_id} เป็น 'Draft' เรียบร้อยแล้ว", parent=self)
            
            # Refresh หน้าจอค้นหา
            self._mp_master_search()
            
            # Refresh หน้าจอหลัก (เผื่อรายการนั้นค้างอยู่ที่หน้าแรก)
            self._load_data()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการ Revert PO: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

    def _mp_master_revert_so(self, so_number):
        """
        (ฟังก์ชันแก้ไข: ตีกลับเฉพาะ SO)
        สำหรับ "ตีกลับ" SO กลับไปเป็น 'Draft' เพื่อให้เซลส์แก้ไข
        **โดยจะไม่กระทบสถานะของ PO ที่มีอยู่แล้ว**
        **และแจ้งเตือนทั้ง Sale หลัก และ Sale Support (ถ้ามี)**
        """
        conn = None
        try:
            conn = self.app_container.get_connection()
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                
                # 1. ค้นหาข้อมูล SO และ Support User Key
                # (เพิ่มการดึง support_user_key เพื่อนำมาแจ้งเตือน)
                cursor.execute("""
                    SELECT id, status, sale_key, support_user_key 
                    FROM commissions 
                    WHERE so_number = %s AND is_active = 1 
                    LIMIT 1
                """, (so_number,))
                so_record = cursor.fetchone()
                
                if not so_record:
                    messagebox.showinfo("ไม่พบข้อมูล", f"ไม่พบ SO: {so_number} ในระบบ", parent=self)
                    return

                so_id = so_record['id']
                so_status = so_record['status']
                so_sale_key = so_record['sale_key']
                if so_status == 'Paid':
                    messagebox.showwarning("ล็อก — ดูได้อย่างเดียว", LOCK_MSG, parent=self)
                    return
                support_key = so_record['support_user_key'] # ดึงรหัส Sale Support

                # 2. สร้างคำเตือน
                warning_message = ""
                if so_status in ('Paid', 'HR Verified'):
                    warning_message = (
                        f"\n\n!! คำเตือนรุนแรง !!\n"
                        f"SO ({so_number}) นี้ อยู่ในสถานะ '{so_status}' แล้ว\n"
                        "การตีกลับอาจส่งผลกระทบต่อข้อมูลการเงินและค่าคอมมิชชั่น\n"
                        "**กรุณาประสานงานกับ HR และบัญชีหากดำเนินการต่อ**"
                    )
                
                # ข้อความยืนยัน
                if not messagebox.askyesno(
                    "ยืนยันการตีกลับ SO (เฉพาะ SO)",
                    f"คุณต้องการตีกลับ SO: {so_number} ใช่หรือไม่?\n\n"
                    f"1. SO จะถูกเปลี่ยนสถานะเป็น 'Draft' (ส่งคืนเซลส์/Support)\n"
                    f"2. ใบสั่งซื้อ (PO) ที่เกี่ยวข้องจะ **ไม่ถูกแก้ไข** และคงสถานะเดิม\n"
                    f"{warning_message}",
                    icon="warning",
                    parent=self
                ):
                    return

                # 3. ดำเนินการตีกลับ (Revert) เฉพาะ SO
                
                # อัปเดต SO ให้เป็น Draft (เพื่อให้เซลส์/Support แก้ไขได้)
                cursor.execute("""
                    UPDATE commissions 
                    SET status = 'Draft', rejection_reason = %s
                    WHERE so_number = %s AND is_active = 1
                """, (f"Reverted by MP ({self.user_key}) on {datetime.now().strftime('%Y-%m-%d')}", so_number))
                
                # 4. ส่ง Notification
                msg_content = f"SO: {so_number} ถูกตีกลับโดย Manager ({self.user_key}) เพื่อให้แก้ไขข้อมูล (PO ไม่ถูกยกเลิก)"

                # 4.1 แจ้งเตือน Sale เจ้าของเคส
                if so_sale_key:
                    cursor.execute(
                        "INSERT INTO notifications (user_key_to_notify, message, is_read) VALUES (%s, %s, FALSE)", 
                        (so_sale_key, msg_content)
                    )
                
                # 4.2 [เพิ่ม] แจ้งเตือน Sale Support (ถ้ามีคนทำให้)
                if support_key and support_key != so_sale_key:
                    msg_support = f"งาน SO: {so_number} ที่คุณดูแล ถูกตีกลับโดย Manager ({self.user_key}) กรุณาตรวจสอบ"
                    cursor.execute(
                        "INSERT INTO notifications (user_key_to_notify, message, is_read) VALUES (%s, %s, FALSE)", 
                        (support_key, msg_support)
                    )

                # 5. บันทึก Audit Log
                log_details = {
                    'reverted_by': self.user_key, 
                    'action': 'Revert SO Only (Keep POs)', 
                    'original_so_status': so_status,
                    'notified_support': support_key
                }
                cursor.execute(
                    "INSERT INTO audit_log (action, table_name, record_id, user_info, changes, timestamp) VALUES (%s, %s, %s, %s, %s, %s)", 
                    ('SO Reverted', 'commissions', so_id, self.user_key, json.dumps(log_details, default=str), datetime.now())
                )

            conn.commit()
            messagebox.showinfo("สำเร็จ", f"ตีกลับ SO: {so_number} เป็น 'Draft' เรียบร้อยแล้ว\n(PO ทั้งหมดยังคงสถานะเดิม)", parent=self)
            
            # Refresh หน้าจอ
            self._mp_master_search()
            self._load_data()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการ Revert SO: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)
    
    # --- END: สิ้นสุด 6 ฟังก์ชันใหม่ ---
    
    
    def _clear_search(self):
        """ล้างข้อความในช่องค้นหาและโหลดข้อมูลทั้งหมดใหม่"""
        self.search_entry.delete(0, 'end')
        self._filter_pending_list()

    def _next_page(self):
        """เลื่อนไปหน้าถัดไป"""
        if self.filtered_df is None: return
        total_pages = (len(self.filtered_df.groupby('so_number')) + self.rows_per_page - 1) // self.rows_per_page
        if self.current_page < total_pages - 1:
            self.current_page += 1
            self._populate_pending_list(self.filtered_df)

    def _prev_page(self):
        """ย้อนกลับไปหน้าก่อนหน้า"""
        if self.current_page > 0:
            self.current_page -= 1
            self._populate_pending_list(self.filtered_df)

    def _load_data(self):
        # Debounce — ยุบการเรียกซ้ำภายใน 500ms ให้เหลือครั้งเดียว
        if hasattr(self, "_load_data_job") and self._load_data_job:
            self.after_cancel(self._load_data_job)
        self._load_data_job = self.after(500, self._do_load_data)

    def _do_load_data(self):
        self._load_data_job = None
        if not self.winfo_exists():
            return
        self._update_manager_dashboard()
        self._load_pending_pos()

    def _so_create_string_vars(self):
        """(เวอร์ชันแก้ไข) สร้าง StringVars ทั้งหมดที่ SOPopupWindow ต้องการ"""
        self.so_shared_vars = {}
        now = datetime.now()
        thai_months_list = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
        
        # --- START: เพิ่มโค้ดทั้งหมดนี้เข้าไป ---
        self.so_shared_vars['thai_months'] = thai_months_list
        self.so_shared_vars['thai_month_map'] = {name: i + 1 for i, name in enumerate(thai_months_list)}
        self.so_shared_vars['customer_type_var'] = tk.StringVar(value="ลูกค้าเก่า")
        self.so_shared_vars['credit_term_var'] = tk.StringVar(value="เงินสด")
        self.so_shared_vars['commission_month_var'] = tk.StringVar(value=thai_months_list[now.month - 1])
        self.so_shared_vars['commission_year_var'] = tk.StringVar(value=str(now.year + 543))
        self.so_shared_vars['payment1_percent_var'] = tk.StringVar(value="ระบุยอดเอง")
        self.so_shared_vars['payment2_percent_var'] = tk.StringVar(value="ระบุยอดเอง")
        self.so_shared_vars['payment_total_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['so_subtotal_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['so_vat_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['so_grand_total_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['so_vs_payment_result_var'] = tk.StringVar(value="-")
        self.so_shared_vars['difference_amount_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['balance_due_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['cash_product_input_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['cash_service_total_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['cash_required_total_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['cash_actual_payment_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['cash_verification_result_var'] = tk.StringVar(value="-")
        
        # ตัวแปรสำหรับคำนวณ VAT ย่อย (ที่เป็นต้นเหตุของปัญหา)
        self.so_shared_vars['sales_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['cutting_drilling_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['other_service_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['shipping_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['card_fee_vat_calc_var'] = tk.StringVar(value="0.00")
        self.so_shared_vars['relocation_vat_calc_var'] = tk.StringVar(value="0.00")

        # ตัวแปรสำหรับตัวเลือก VAT/CASH
        self.so_shared_vars['sales_service_vat_option'] = tk.StringVar(value="VAT")
        self.so_shared_vars['cutting_drilling_fee_vat_option'] = tk.StringVar(value="VAT")
        self.so_shared_vars['other_service_fee_vat_option'] = tk.StringVar(value="VAT")
        self.so_shared_vars['shipping_vat_option_var'] = tk.StringVar(value="VAT")
        self.so_shared_vars['credit_card_fee_vat_option_var'] = tk.StringVar(value="VAT")
        self.so_shared_vars['relocation_cost_vat_option'] = tk.StringVar(value="VAT")

        # ตัวแปรอื่นๆ
        self.so_shared_vars['delivery_type_var'] = tk.StringVar(value="ซัพพลายเออร์จัดส่ง")
    
    def _open_so_editor_for_mp(self, so_number):
        """เปิดหน้าต่างแก้ไข SO สำหรับ MP"""
        try:
            # ค้นหา SO ID จาก SO Number ก่อน
            so_df = pd.read_sql_query("SELECT * FROM commissions WHERE so_number = %s AND is_active = 1 LIMIT 1", self.pg_engine, params=(so_number,))
            if so_df.empty:
                messagebox.showerror("ไม่พบข้อมูล", f"ไม่พบข้อมูล SO: {so_number}", parent=self)
                return
            
            # เปิดหน้าต่างแก้ไข SO
            SOPopupWindow(
                master=self, 
                app_container=self.app_container, 
                sales_data=so_df.iloc[0].to_dict(), 
                so_shared_vars=self.so_shared_vars, 
                sale_theme=self.app_container.THEME["sale"],
                on_save_callback=self._load_data # Refresh หน้าจอหลักหลังบันทึก
            )
        except Exception as e:
            messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถเปิดหน้าต่างแก้ไข SO ได้: {e}", parent=self)
            traceback.print_exc()
    
    def _prepare_data_for_pdf(self, po_header_data, po_items_data, po_payments_data):
        """
        ฟังก์ชัน Helper สำหรับแปลงข้อมูล PO ให้อยู่ในรูปแบบที่ PDF Generator ต้องการ
        """
        # เริ่มต้นด้วยข้อมูล header ของ PO ทั้งหมด
        pdf_data = po_header_data.copy()

        # --- 1. แปลงข้อมูลการชำระเงิน (Payments) ---
        # ตั้งค่าเริ่มต้นให้เป็น 0.00 ทั้งหมด
        payment_keys = ['deposit_amount', 'balance_due_po', 'full_payment_amount', 'cn_refund_amount']
        for key in payment_keys:
            pdf_data[key] = 0.0
        
        # วนลูปเพื่อดึงข้อมูลจาก payments_data มาใส่ใน key ที่ถูกต้อง
        for payment in po_payments_data:
            amount = payment.get('amount', 0.0)
            payment_date = pd.to_datetime(payment.get('payment_date')).strftime('%Y-%m-%d') if pd.notna(payment.get('payment_date')) else ''
            
            if payment['payment_type'] == 'Payment 1':
                pdf_data['deposit_amount'] += amount
                pdf_data['deposit_date'] = payment_date
            elif payment['payment_type'] == 'Payment 2':
                pdf_data['deposit_amount'] += amount # ยอดมัดจำคือผลรวมของ Payment 1 และ 2
                pdf_data['deposit_date'] = payment_date # ใช้วันที่ของรายการล่าสุด
            elif payment['payment_type'] == 'Full Payment':
                pdf_data['full_payment_amount'] = amount
                pdf_data['full_payment_date'] = payment_date
            elif payment['payment_type'] == 'CN Refund':
                pdf_data['cn_refund_amount'] = amount
                pdf_data['cn_refund_date'] = payment_date
        
        # คำนวณยอดค้างชำระ (Balance Due)
        grand_total = pdf_data.get('grand_total', 0.0) or 0.0
        total_paid = pdf_data['deposit_amount'] + pdf_data['full_payment_amount']
        pdf_data['balance_due_po'] = grand_total - total_paid
        pdf_data['net_payable_po'] = grand_total - (pdf_data.get('wht_3_percent_po', 0.0) or 0.0)

        # --- 2. แปลงข้อมูลค่าจัดส่ง (Shipping) ---
        pdf_data['shipping_cost_1'] = pdf_data.get('shipping_to_stock_cost', 0.0)
        pdf_data['shipping_vat_type_1'] = pdf_data.get('shipping_to_stock_vat_type', 'CASH')
        pdf_data['shipper_1'] = pdf_data.get('shipping_to_stock_shipper', '')
        
        pdf_data['shipping_cost_2'] = pdf_data.get('shipping_to_site_cost', 0.0)
        pdf_data['shipping_vat_type_2'] = pdf_data.get('shipping_to_site_vat_type', 'CASH')
        pdf_data['shipper_2'] = pdf_data.get('shipping_to_site_shipper', '')
        
        # --- 3. แปลงข้อมูลผู้อนุมัติ (Approvers) ---
        # ชื่อผู้อนุมัติถูกดึงมาด้วยชื่อที่ถูกต้องแล้ว (approver_1, approver_2, approver_3)
        # แต่เราอาจจะต้องใส่ค่าว่างไว้เผื่อกรณีที่ยังไม่มีข้อมูล
        pdf_data['creator_user'] = pdf_data.get('user_name', '')
        pdf_data['approver_1'] = pdf_data.get('approver_1', '')
        pdf_data['approver_2'] = pdf_data.get('approver_2', '')
        pdf_data['approver_3'] = pdf_data.get('approver_3', '')

        return pdf_data

    def _print_selected_po_from_manager(self, po_id):
        """
        ฟังก์ชันสำหรับดึงข้อมูล PO และ SO ที่สมบูรณ์เพื่อส่งไปสร้าง PDF
        (ใช้ Logic เดียวกับ purchasing_screen.py)
        """
        try:
            # นี่คือ Query ที่ถูกต้องและสมบูรณ์ที่สุด
            query = """
                SELECT
                    po.*, c.*,
                    u_po.sale_name AS user_name,
                    u_so.sale_name AS sale_name,
                    m1.sale_name AS approver_1,
                    m2.sale_name AS approver_2,
                    d.sale_name AS approver_3
                FROM purchase_orders po
                LEFT JOIN commissions c ON po.so_number = c.so_number AND c.is_active = 1
                LEFT JOIN sales_users u_po ON po.user_key = u_po.sale_key
                LEFT JOIN sales_users u_so ON c.sale_key = u_so.sale_key
                LEFT JOIN sales_users m1 ON po.approver_manager1_key = m1.sale_key
                LEFT JOIN sales_users m2 ON po.approver_manager2_key = m2.sale_key
                LEFT JOIN sales_users d ON po.approver_director_key = d.sale_key
                WHERE po.id = %s LIMIT 1;
            """
            po_df = pd.read_sql_query(query, self.pg_engine, params=(po_id,))
            if po_df.empty:
                messagebox.showerror("Error", "ไม่พบข้อมูล PO ที่เลือก", parent=self)
                return

            header_data = po_df.iloc[0].to_dict()

            # ดึง customer_code แยก
            try:
                cust_name = header_data.get('customer_name', '')
                cc_df = pd.read_sql_query("SELECT customer_code FROM customers WHERE customer_name = %s LIMIT 1", self.pg_engine, params=(cust_name,))
                header_data['customer_code'] = cc_df.iloc[0]['customer_code'] if not cc_df.empty else ''
            except Exception:
                header_data['customer_code'] = ''

            items_df = pd.read_sql_query("SELECT * FROM purchase_order_items WHERE purchase_order_id = %s ORDER BY id", self.pg_engine, params=(po_id,))
            payments_df = pd.read_sql_query("SELECT * FROM purchase_order_payments WHERE purchase_order_id = %s ORDER BY id", self.pg_engine, params=(po_id,))

            all_po_data = [{
                "header": header_data,
                "items": items_df.to_dict('records'),
                "payments": payments_df.to_dict('records')
            }]

            # ส่งข้อมูลที่ครบถ้วนไปให้ฟังก์ชันสร้าง PDF
            from po_document_generator import generate_multi_po_pdf
            generate_multi_po_pdf(so_header_data=header_data, all_po_data=all_po_data)

        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"เกิดข้อผิดพลาดในการเตรียมข้อมูลเพื่อพิมพ์: {e}", parent=self)
            traceback.print_exc()

    def _open_po_print_dialog(self):
        """
        (แก้ไข) เปิดหน้าต่างสำหรับเลือก SO เพื่อพิมพ์ PO ทั้งหมดที่เกี่ยวข้อง
        """
        try:
            from po_selection_dialog import SOSelectionPrintDialog # Import ซ้ำเพื่อความแน่นอน
            dialog = SOSelectionPrintDialog(
                master=self, 
                pg_engine=self.app_container.pg_engine, 
                print_callback=self._print_all_pos_for_so # <-- ส่ง callback ไปยังฟังก์ชันใหม่
            )
        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"ไม่สามารถเปิดหน้าต่างเลือก SO ได้: {e}", parent=self)
            traceback.print_exc()
    
    def _print_all_pos_for_so(self, so_number):
        """
        (เวอร์ชันแก้ไข) รวบรวมข้อมูลทั้งหมดของ SO และ PO ที่เกี่ยวข้องเพื่อส่งไปสร้าง PDF
        """
        try:
            # 1. ดึงข้อมูล Header ของ SO (เหมือนเดิม)
            so_query = """
                SELECT c.*, u_so.sale_name AS sale_name
                FROM commissions c
                LEFT JOIN sales_users u_so ON c.sale_key = u_so.sale_key
                WHERE c.so_number = %s AND c.is_active = 1 LIMIT 1;
            """
            so_header_df = pd.read_sql_query(so_query, self.pg_engine, params=(so_number,))
            if so_header_df.empty:
                messagebox.showerror("Error", f"ไม่พบข้อมูล SO: {so_number}", parent=self)
                return
            so_header_data = so_header_df.iloc[0].to_dict()

            # ดึง customer_code แยก
            try:
                cust_name = so_header_data.get('customer_name', '')
                cc_df = pd.read_sql_query("SELECT customer_code FROM customers WHERE customer_name = %s LIMIT 1", self.pg_engine, params=(cust_name,))
                so_header_data['customer_code'] = cc_df.iloc[0]['customer_code'] if not cc_df.empty else ''
            except Exception:
                so_header_data['customer_code'] = ''

            # 2. ดึงข้อมูล PO ทั้งหมดที่เกี่ยวข้อง (เหมือนเดิม)
            po_query = """
                SELECT po.*, u_po.sale_name AS user_name,
                    m1.sale_name AS approver_1, m2.sale_name AS approver_2, d.sale_name AS approver_3
                FROM purchase_orders po
                LEFT JOIN sales_users u_po ON po.user_key = u_po.sale_key
                LEFT JOIN sales_users m1 ON po.approver_manager1_key = m1.sale_key
                LEFT JOIN sales_users m2 ON po.approver_manager2_key = m2.sale_key
                LEFT JOIN sales_users d ON po.approver_director_key = d.sale_key
                WHERE po.so_number = %s AND po.status = 'Approved';
            """
            all_po_df = pd.read_sql_query(po_query, self.pg_engine, params=(so_number,))
            
            # 3. เตรียมข้อมูลสำหรับส่งไปสร้าง PDF (*** ส่วนที่แก้ไข ***)
            all_po_data_list = []
            for _, po_row in all_po_df.iterrows():
                po_id = po_row['id']
                items_df = pd.read_sql("SELECT * FROM purchase_order_items WHERE purchase_order_id = %s ORDER BY id", self.pg_engine, params=(po_id,))
                payments_df = pd.read_sql("SELECT * FROM purchase_order_payments WHERE purchase_order_id = %s ORDER BY id", self.pg_engine, params=(po_id,))
                
                # *** เรียกใช้ฟังก์ชันแปลงข้อมูลตรงนี้ ***
                prepared_header = self._prepare_data_for_pdf(
                    po_row.to_dict(), 
                    items_df.to_dict('records'), 
                    payments_df.to_dict('records')
                )
                
                all_po_data_list.append({
                    "header": prepared_header, # <-- ใช้ข้อมูลที่ผ่านการแปลงแล้ว
                    "items": items_df.to_dict('records'),
                    "payments": payments_df.to_dict('records') # ส่งไปเผื่อ แต่ปัจจุบันไม่ได้ใช้
                })
            
            # 4. เรียกใช้ฟังก์ชันสร้าง PDF (เหมือนเดิม)
            from po_document_generator import generate_multi_po_pdf
            generate_multi_po_pdf(so_header_data=so_header_data, all_po_data=all_po_data_list)

        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"เกิดข้อผิดพลาดในการเตรียมข้อมูลเพื่อพิมพ์: {e}", parent=self)
            traceback.print_exc()
   
    def _open_approved_po_history(self):
        """เปิดหน้าต่างประวัติ PO ที่อนุมัติแล้วโดยตรง"""
        try:
            PurchaseHistoryWindow(master=self, app_container=self.app_container)
        except Exception as e:
            messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถเปิดหน้าต่างประวัติได้: {e}", parent=self)    

    def _create_header(self):
        header_frame = CTkFrame(self, fg_color="transparent")
        header_frame.grid(row=0, column=0, sticky="ew", padx=20, pady=(10,0))
        
        # ส่วนแสดงชื่อ
        CTkLabel(header_frame, text=f"หน้าจอหัวหน้าฝ่ายจัดซื้อ: {self.user_name}", 
                 font=CTkFont(size=22, weight="bold"), 
                 text_color=self.theme["header"]).pack(side="left")
        
        # Container สำหรับปุ่มด้านขวา (show/hide ตาม active tab)
        button_container = CTkFrame(header_frame, fg_color="transparent")
        button_container.pack(side="right")
        self.header_btn_container = button_container  # เก็บ ref ไว้ toggle
        
        # 1. ปุ่มอนุมัติ
        self.approve_all_button = CTkButton(button_container, 
                                            text="อนุมัติทุกรายการที่ค้างอยู่ (0)", 
                                            command=self._approve_all_pending_pos,
                                            fg_color="#84CC16", # สีเขียวมะนาว
                                            hover_color="#65A30D",
                                            state="disabled") # เริ่มต้นที่ปิดใช้งาน
        self.approve_all_button.pack(side="left", padx=5)

        # 2. ปุ่มจัดการ PO
        CTkButton(button_container, text="📄 พิมพ์ใบสั่งซื้อ PO", command=self._open_po_print_dialog, fg_color="#7C3AED", hover_color="#6D28D9").pack(side="left", padx=5)
        
        # [❌ ลบปุ่ม "ดึงงาน PO กลับมาแก้ไข" ออกไปแล้วตามที่ขอครับ]

        # 3. ปุ่มดูประวัติ
        CTkButton(button_container, text="ประวัติการตีกลับ", command=self._open_rejection_history, fg_color="#EF4444", hover_color="#B91C1C").pack(side="left", padx=5)
        
        # ปุ่มสำหรับ MP (ดู Log แก้ไขค่าขนส่ง)
        CTkButton(button_container, 
                  text="📜 ประวัติแก้ค่าขนส่ง", 
                  command=self._open_transport_log_viewer_mp, 
                  fg_color="#6366f1", hover_color="#4f46e5" # สี Indigo
        ).pack(side="left", padx=5)

        CTkButton(button_container, text="ดูประวัติ PO ที่อนุมัติแล้ว", command=self._open_approved_po_history).pack(side="left", padx=5)
        
        # ปุ่มประวัติการยกเลิก
        CTkButton(button_container, text="ประวัติการยกเลิก", 
                  command=self._open_cancelled_history, 
                  fg_color="#B91C1C", 
                  hover_color="#991B1B").pack(side="left", padx=5)

        # ปุ่มยกเลิก SO
        CTkButton(button_container, text="⚠️ ยกเลิก SO", 
                  command=self._manual_cancel_so_process, 
                  fg_color="#991B1B", 
                  hover_color="#7F1D1D",
                  width=100).pack(side="left", padx=5)

        # 4. ปุ่ม System / Export
        CTkButton(button_container, text="Refresh", width=80, command=self._load_data).pack(side="left", padx=5)
        CTkButton(button_container, text="PDF (อนุมัติ)", width=100, command=lambda: export_approved_pos_to_pdf(self, self.pg_engine), fg_color="#c026d3", hover_color="#a21caf").pack(side="left", padx=5)
        CTkButton(button_container, text="Excel (อนุมัติ)", width=100, command=lambda: export_approved_pos_to_excel(self, self.pg_engine), fg_color="#107C41", hover_color="#0B532B").pack(side="left", padx=5)    
        
        # 5. ปุ่ม Logout
        CTkButton(button_container, text="ออก", width=60, command=self.app_container.show_login_screen, fg_color="transparent", border_color="#D32F2F", text_color="#D32F2F", border_width=2, hover_color="#FFEBEE").pack(side="left", padx=5)

    def _on_tab_changed(self, tab_name=None):
        """แสดง/ซ่อน header buttons ตาม active tab"""
        active = self.tab_view.get()
        if active == "ภาพรวมและอนุมัติ (Manager View)":
            self.header_btn_container.pack(side="right")
        else:
            self.header_btn_container.pack_forget()


    # -------------------------------------------------------------------------
    #  ฟังก์ชันสำหรับระบบยกเลิก SO (Manual Cancel)
    # -------------------------------------------------------------------------
    def _manual_cancel_so_process(self):
        """เริ่มกระบวนการยกเลิก SO โดยการถามเลขที่ SO ก่อน"""
        # 1. ถามเลขที่ SO
        dialog = CTkInputDialog(text="ระบุเลขที่ SO ที่ต้องการยกเลิก :", title="ยกเลิก SO")
        so_number = dialog.get_input()
        
        if not so_number: return
        so_number = so_number.strip().upper()

        # 2. ตรวจสอบว่า SO นี้มีอยู่จริงและสถานะยกเลิกได้หรือไม่
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("SELECT id, customer_name, status, sale_key FROM commissions WHERE so_number = %s", (so_number,))
                result = cursor.fetchone()
                
                if not result:
                    messagebox.showerror("ไม่พบข้อมูล", f"ไม่พบ SO หมายเลข: {so_number} ในระบบ")
                    return
                
                so_id, customer, status, sale_key = result

                # เช็คสถานะ (ป้องกันการยกเลิกรายการที่จ่ายเงินไปแล้ว)
                if status in ['Paid', 'HR Verified']:
                    messagebox.showerror("ไม่สามารถยกเลิกได้", 
                                         f"SO นี้สถานะคือ '{status}' (จ่ายเงิน/ยืนยันแล้ว)\nไม่สามารถยกเลิกผ่านเมนูนี้ได้ ต้องติดต่อ Admin เท่านั้น")
                    return
                
                if status == 'Cancelled':
                    messagebox.showinfo("แจ้งเตือน", "SO นี้ถูกยกเลิกไปแล้ว")
                    return

                # 3. แสดงข้อมูลยืนยันความถูกต้อง
                msg = (f"พบข้อมูล SO: {so_number}\n"
                       f"ลูกค้า: {customer}\n"
                       f"เซลส์: {sale_key}\n"
                       f"สถานะปัจจุบัน: {status}\n\n"
                       f"คุณต้องการ 'ยกเลิก' รายการนี้ และไม่นำไปคิดค่าคอมมิชชั่น ใช่หรือไม่?")
                
                if not messagebox.askyesno("ยืนยัน SO", msg, icon="warning"):
                    return

                # 4. เรียก Dialog ถามเหตุผล (ใช้ไฟล์ cancellation_dialog.py ที่ทำไว้)
                from cancellation_dialog import CancellationReasonDialog
                CancellationReasonDialog(self, lambda reason: self._execute_cancel_so(so_number, so_id, sale_key, reason))

        except Exception as e:
            messagebox.showerror("Error", f"เกิดข้อผิดพลาด: {e}")
        finally:
            if conn: self.app_container.release_connection(conn)

    def _execute_cancel_so(self, so_number, so_id, sale_key, reason):
        """บันทึกการยกเลิกลง Database"""
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                # A. อัปเดตตาราง commissions
                # is_active = 0 เพื่อซ่อนจากหน้าคำนวณ
                cursor.execute("""
                    UPDATE commissions 
                    SET status = 'Cancelled', is_active = 0, rejection_reason = %s 
                    WHERE id = %s
                """, (f"Cancelled by MP: {reason}", so_id))

                # B. อัปเดต PO ทั้งหมดของ SO นี้ให้เป็น Cancelled
                cursor.execute("""
                    UPDATE purchase_orders 
                    SET status = 'Cancelled', approval_status = 'Cancelled' 
                    WHERE so_number = %s
                """, (so_number,))

                # C. แจ้งเตือนเซลส์
                msg = f"SO: {so_number} ถูกยกเลิกโดยฝ่ายจัดซื้อ (MP)\nสาเหตุ: {reason}\n(รายการนี้จะไม่ถูกนำไปคำนวณค่าคอมมิชชั่น)"
                cursor.execute("""
                    INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id, timestamp)
                    VALUES (%s, %s, FALSE, %s, NOW())
                """, (sale_key, msg, so_id))

                # D. Audit Log
                log_detail = json.dumps({"action": "Manual Cancel", "reason": reason, "by": self.user_name})
                cursor.execute("""
                    INSERT INTO audit_log (action, table_name, record_id, user_info, changes, timestamp)
                    VALUES (%s, %s, %s, %s, %s, NOW())
                """, ('Cancel SO', 'commissions', so_id, self.app_container.current_user_key, log_detail))

            conn.commit()
            messagebox.showinfo("สำเร็จ", f"ยกเลิก SO: {so_number} เรียบร้อยแล้ว")
            
            # Refresh หน้าจอ (เผื่อ SO นั้นค้างอยู่ในลิสต์อนุมัติ)
            self._load_data()

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"บันทึกไม่สำเร็จ: {e}")
        finally:
            if conn: self.app_container.release_connection(conn)
     
    def _open_cancelled_history(self):
        """เปิดหน้าต่างดูประวัติ SO ที่ถูกยกเลิก"""
        from history_windows import CancelledHistoryWindow
        try:
            CancelledHistoryWindow(self, self.app_container)
        except Exception as e:
            tk.messagebox.showerror("Error", f"ไม่สามารถเปิดหน้าต่างได้: {e}")
    
    def _open_so_detail_window(self, so_number):
        if self.so_detail_window is None or not self.so_detail_window.winfo_exists():
            self.so_detail_window = SOPendingDetailWindow(self, so_number)
        else:
            self.so_detail_window.focus()
            
    def _open_reopen_po_window(self):
        if self.reopen_window is None or not self.reopen_window.winfo_exists():
         self.reopen_window = ReopenPOWindow(self) 
        else:
         self.reopen_window.focus()

    def _create_so_group_card(self, row_data):
        """(เวอร์ชันแก้ไข) สร้างการ์ด SO พร้อมแสดงชื่อเจ้าของ"""
        so_number = row_data['so_number']
        po_count = row_data['po_count']
        so_owner = row_data.get('so_owner', 'Unknown') # ดึงชื่อเจ้าของ

        card = CTkFrame(self.main_frame, border_width=1, corner_radius=10, fg_color="#F9FAFB")
        header = CTkFrame(card, fg_color="transparent")
        header.pack(fill="x", padx=10, pady=10)
        header.grid_columnconfigure(0, weight=1)

        # แก้ไข: เพิ่มชื่อเจ้าของในวงเล็บ
        display_text = f"SO: {so_number} (เจ้าของ: {so_owner}) | มี {po_count} POs รออนุมัติ"
        
        CTkLabel(header, text=display_text, font=self.header_font).grid(row=0, column=0, sticky="w")
        
        action_frame = CTkFrame(header, fg_color="transparent")
        action_frame.grid(row=0, column=1, sticky="e")
        
        detail_frame = CTkFrame(card, fg_color="transparent")
        
        approve_all_button = CTkButton(action_frame, 
                                    text=f"อนุมัติทั้งหมด ({po_count})", 
                                    command=lambda s=so_number: self._approve_all_for_so(s),
                                    fg_color="#16A34A",
                                    hover_color="#15803D")
        approve_all_button.pack(side="right", padx=(10,0))

        edit_so_button = CTkButton(action_frame, 
                                text="ดู/แก้ไขข้อมูล SO", 
                                command=lambda s=so_number: self._open_so_editor_for_mp(s),
                                fg_color="#3B82F6",
                                hover_color="#2563EB")
        edit_so_button.pack(side="right", padx=5)
        
        CTkButton(action_frame, text="ดูสรุปรายการสินค้า", command=lambda s=so_number: self._open_so_detail_window(s)).pack(side="right", padx=5)
        CTkButton(action_frame, text="แสดง/ซ่อน PO ย่อย", width=150, command=lambda s=so_number, df=detail_frame: self._toggle_po_details(s, df)).pack(side="right", padx=5)
        
        return card
    
    def _approve_po(self, po_id, confirm=True):
        """(เวอร์ชันแก้ไข) อนุมัติ PO ในขั้นตอนเดียว"""
        
        if confirm and not messagebox.askyesno("ยืนยันการอนุมัติ", f"คุณต้องการอนุมัติ PO ID: {po_id} ใช่หรือไม่?", parent=self):
            return
        
        conn = self.app_container.get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                # ดึงข้อมูล SO Number และสถานะปัจจุบัน
                cursor.execute("SELECT so_number, approval_status FROM purchase_orders WHERE id = %s", (po_id,))
                po = cursor.fetchone()
                if not po:
                    messagebox.showerror("ผิดพลาด", "ไม่พบ PO ที่ต้องการอนุมัติ", parent=self)
                    return
                
                so_number = po['so_number']
                current_status = po['approval_status']

                # --- START: แก้ไข Logic การอนุมัติให้ง่ายขึ้น ---
                # ตรวจสอบว่า PO อยู่ในสถานะที่อนุมัติได้หรือไม่
                allowed_statuses = ['Pending Mgr 1']
                if self.user_role == 'Director':
                    allowed_statuses.append('Pending Director')

                if current_status not in allowed_statuses:
                    messagebox.showinfo("ข้อมูลล่าสุด", f"PO นี้ไม่อยู่ในสถานะที่รออนุมัติจากคุณ (สถานะปัจจุบัน: {current_status})", parent=self)
                    self._load_data()
                    return

                # อัปเดตสถานะเป็น Approved ทันที
                set_clauses = "status = %s, approval_status = %s, last_modified_by = %s"
                params = ["Approved", "Approved", self.user_key]

                if self.user_role == 'Director':
                    set_clauses += ", approver_director_key = %s, approval_date_director = %s"
                    params.extend([self.user_key, datetime.now()])
                else: # Purchasing Manager
                    set_clauses += ", approver_manager1_key = %s, approval_date_manager1 = %s"
                    params.extend([self.user_key, datetime.now()])
                
                params.append(po_id)
                sql_query = f"UPDATE purchase_orders SET {set_clauses} WHERE id = %s"
                cursor.execute(sql_query, tuple(params))
                # --- END ---

            conn.commit()
            
            if confirm:
                messagebox.showinfo("สำเร็จ", "อนุมัติรายการเรียบร้อยแล้ว", parent=self)
            
            self._update_ui_after_action(po_id, so_number)
            
            # <<< START: แก้ไขชื่อฟังก์ชันที่เรียกผิดตรงนี้ >>>
            # ตรวจสอบว่า SO นี้ควรส่งต่อไปให้ Sale Manager หรือยัง
            if so_number:
                self._check_and_forward_so_to_sale_manager(so_number) 
            # <<< END >>>

        except Exception as e:
            if conn: conn.rollback()
            if confirm: messagebox.showerror("ผิดพลาด", f"ไม่สามารถอนุมัติได้: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)
              

    def _check_and_forward_so_to_sale_manager(self, so_number):
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                # ตรวจสอบจำนวน PO ทั้งหมดและที่อนุมัติแล้ว (เหมือนเดิม)
                cursor.execute("""
                    SELECT COUNT(id) FROM purchase_orders 
                    WHERE so_number = %s AND status NOT IN ('Draft', 'Rejected')
                """, (so_number,))
                total_pos = cursor.fetchone()[0]

                cursor.execute("""
                    SELECT COUNT(id) FROM purchase_orders 
                    WHERE so_number = %s AND status = 'Approved'
                """, (so_number,))
                approved_pos = cursor.fetchone()[0]

                # เงื่อนไข: ถ้า PO ทุกใบของ SO นี้ถูกอนุมัติครบแล้ว
                if total_pos > 0 and total_pos == approved_pos:
                    print(f"All POs for SO {so_number} are approved. Forwarding to HR.")
                    
                    # <<< START: จุดแก้ไขสำคัญ >>>
                    # เปลี่ยนสถานะ SO เป็น 'PO Sent' เพื่อส่งไปให้ HR
                    new_so_status = 'PO Sent'
                    cursor.execute("""
                        UPDATE commissions SET status = %s 
                        WHERE so_number = %s AND is_active = 1
                          AND status NOT IN ('Edit Requested', 'Edit Approved', 'Edit Review', 'HR Verified', 'Paid')
                          AND status NOT IN %s  -- SO ฝั่งเซลส์ (เช่นถูกตีกลับ) ห้ามดันไปหา HR
                    """, (new_so_status, so_number, SALES_SIDE_STATUSES))
                    # <<< END: สิ้นสุดการแก้ไข >>>
                    # SO ที่ยังเป็น HR Verified/Paid ตรงนี้ (เช่น กรรมการแก้ PO) ไม่ย้อนสถานะ และไม่ต้องแจ้ง HR
                    forwarded = cursor.rowcount > 0

                    # สร้าง Notification แจ้งเตือนฝ่าย HR
                    cursor.execute("SELECT sale_key FROM sales_users WHERE role = 'HR' AND status = 'Active'")
                    hr_keys = [row[0] for row in cursor.fetchall()] if forwarded else []
                    
                    message = f"SO: {so_number} มี PO ที่อนุมัติครบแล้ว รอการตรวจสอบจากท่าน"
                    for hr_key in hr_keys:
                        cursor.execute("""
                            INSERT INTO notifications (user_key_to_notify, message, is_read) 
                            VALUES (%s, %s, FALSE)
                        """, (hr_key, message))
                    
                    conn.commit()
                else:
                    print(f"SO {so_number} still has pending POs ({approved_pos}/{total_pos} approved). Waiting for completion.")
                    
        except Exception as e:
            print(f"Error in _check_and_forward_so_to_hr: {e}") 
            if conn: conn.rollback()
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

    def _create_approval_notification(self, cursor, po_id, next_status):
        cursor.execute("SELECT po_number, approver_manager1_key, approver_manager2_key FROM purchase_orders WHERE id = %s", (po_id,))
        po_info = cursor.fetchone()
        if not po_info: return
        po_number = po_info['po_number']
        
        message = ""
        user_keys_to_notify = []

        if next_status == 'Approved':
            cursor.execute("SELECT user_key FROM purchase_orders WHERE id = %s", (po_id,))
            user_keys_to_notify = [row['user_key'] for row in cursor.fetchall()]
            message = f"PO ของคุณ ({po_number}) ได้รับการอนุมัติครบถ้วนแล้ว"
        
        elif next_status == 'Pending Mgr 2':
            cursor.execute("SELECT sale_key FROM sales_users WHERE role = 'Purchasing Manager' AND status = 'Active' AND sale_key != %s", (self.user_key,))
            user_keys_to_notify = [row['sale_key'] for row in cursor.fetchall()]
            message = f"PO ({po_number}) รอการอนุมัติจากผู้จัดการคนที่ 2"

        elif next_status == 'Pending Director':
            cursor.execute("SELECT sale_key FROM sales_users WHERE role = 'Director' AND status = 'Active'")
            user_keys_to_notify = [row['sale_key'] for row in cursor.fetchall()]
            message = f"PO ({po_number}) ยอดสูง รอการอนุมัติจากท่าน"

        for user_key in user_keys_to_notify:
            cursor.execute("INSERT INTO notifications (user_key_to_notify, message, related_po_id) VALUES (%s, %s, %s)", (user_key, message, po_id))

    def _reject_po(self, po_id):
        dialog = RejectionReasonDialog(self)
        self.wait_window(dialog)
        reason = getattr(dialog, '_reason_string', None)
        if reason is None:
            return

        conn = self.app_container.get_connection()
        try:
            # <<< START: จุดที่แก้ไข >>>
            so_number_to_update = "" # สร้างตัวแปรเปล่าไว้ก่อน
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                
                # 1. ดึงข้อมูล SO Number มาเก็บไว้ก่อนที่จะทำ Action
                cursor.execute("SELECT user_key, po_number, so_number FROM purchase_orders WHERE id = %s", (po_id,))
                po_info = cursor.fetchone()
                if not po_info:
                    messagebox.showerror("ผิดพลาด", "ไม่พบ PO ที่ต้องการปฏิเสธ", parent=self)
                    return
                
                po_creator_key, po_number, so_number_to_update = po_info['user_key'], po_info['po_number'], po_info['so_number']

                # 2. อัปเดตสถานะ PO ให้เป็น 'Rejected' และบันทึกเหตุผล (เหมือนเดิม)
                cursor.execute("""
                    UPDATE purchase_orders 
                    SET status = 'Rejected', approval_status = 'Rejected', rejection_reason = %s, last_modified_by = %s
                    WHERE id = %s
                """, (reason.strip(), self.user_key, po_id))

                # 3. สร้าง Notification (เหมือนเดิม)
                message_to_pu = f"PO: {po_number} ของคุณถูกปฏิเสธโดย Manager\nเหตุผล: {reason.strip()}"
                cursor.execute("INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id) VALUES (%s, %s, FALSE, %s)", 
                               (po_creator_key, message_to_pu, po_id))

                # 4. บันทึก Audit Log (เหมือนเดิม)
                log_details = {'rejected_by': self.user_key, 'reason': reason.strip()}
                cursor.execute("INSERT INTO audit_log (action, table_name, record_id, user_info, changes, timestamp) VALUES (%s, %s, %s, %s, %s, %s)", 
                               ('PO Rejected', 'purchase_orders', po_id, po_creator_key, json.dumps(log_details), datetime.now()))

            conn.commit()
            messagebox.showinfo("สำเร็จ", "ปฏิเสธ PO และส่งกลับให้ฝ่ายจัดซื้อเรียบร้อยแล้ว", parent=self)
            
            # 5. เรียกใช้ฟังก์ชันอัปเดต UI โดยใช้ตัวแปรที่เก็บไว้
            self._update_ui_after_action(po_id, so_number_to_update)
            # <<< END: สิ้นสุดการแก้ไข >>>

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("Database Error", f"เกิดข้อผิดพลาดในการปฏิเสธ PO: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

    def _update_ui_after_action(self, po_id, so_number):
        """
        (เวอร์ชันแก้ไข) อัปเดต UI อย่างชาญฉลาดหลังจากอนุมัติหรือปฏิเสธ PO
        """
        # 1. หา PO card ที่เพิ่งกระทำไปแล้วลบออกจากหน้าจอ
        if po_id in self.po_cards:
            po_card_widget = self.po_cards.pop(po_id)
            if po_card_widget.winfo_exists():
                po_card_widget.destroy()

        # 2. อัปเดต DataFrame หลัก โดยการลบแถวของ PO ที่เพิ่งกระทำออกไป
        self.all_pending_df = self.all_pending_df[self.all_pending_df['id'] != po_id].copy()

        # 3. อัปเดตการ์ด SO และปุ่มสรุปทั้งหมด
        self._update_all_counts(so_number_to_update=so_number)

    def _update_all_counts(self, so_number_to_update=None):
        """
        (เวอร์ชันแก้ไข) อัปเดต SO Card ที่เกี่ยวข้อง และปุ่มสรุปด้านบน
        """
        if so_number_to_update:
            so_card_widget = self.so_cards.get(so_number_to_update)
            if so_card_widget and so_card_widget.winfo_exists():
                # นับจำนวน PO ที่เหลืออยู่ของ SO นี้จาก DataFrame
                remaining_count = len(self.all_pending_df[self.all_pending_df['so_number'] == so_number_to_update])
                
                if remaining_count > 0:
                    # ยังมี PO เหลืออยู่ ให้อัปเดตข้อความ
                    label = so_card_widget.winfo_children()[0].winfo_children()[0]
                    label.configure(text=f"SO: {so_number_to_update} (มี {remaining_count} POs รออนุมัติ)")
                    
                    # อัปเดตปุ่ม "อนุมัติทั้งหมด" ของ SO card นั้นๆ
                    action_frame = so_card_widget.winfo_children()[0].winfo_children()[1]
                    approve_all_button = action_frame.winfo_children()[0]
                    approve_all_button.configure(text=f"อนุมัติทั้งหมด ({remaining_count})")
                else:
                    # ไม่มี PO เหลือแล้ว ลบ SO Card ทิ้ง
                    so_card_widget.destroy()
                    self.so_cards.pop(so_number_to_update, None)
        
        # อัปเดตปุ่มใหญ่ด้านบนสุดเสมอ
        total_pending_count = len(self.all_pending_df)
        if hasattr(self, 'approve_all_button') and self.approve_all_button.winfo_exists():
            self.approve_all_button.configure(text=f"อนุมัติทุกรายการที่ค้างอยู่ ({total_pending_count})")
            self.approve_all_button.configure(state="normal" if total_pending_count > 0 else "disabled")

    def _on_destroy(self, event):
        if hasattr(event, 'widget') and event.widget is self:
            self._stop_polling()
            if hasattr(self, "_load_data_job") and self._load_data_job:
                try:
                    self.after_cancel(self._load_data_job)
                except Exception:
                    pass
                self._load_data_job = None

    def _start_polling(self):
        self._stop_polling()
        self.polling_job_id = self.after(300000, self._perform_polling)
        
    def _stop_polling(self):
        if self.polling_job_id: self.after_cancel(self.polling_job_id); self.polling_job_id = None
        
    def _perform_polling(self):
        self._load_pending_pos()
        self.polling_job_id = self.after(300000, self._perform_polling) #<-- เปลี่ยนเป็น 300000 (5 นาที)
        
    def _create_dashboard_view(self, parent_tab):
        dashboard_frame = CTkFrame(parent_tab, corner_radius=10, border_width=1) # <-- ใช้ parent_tab
        dashboard_frame.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")
        
        # --- Frame สำหรับฟิลเตอร์ ---
        filter_container = CTkFrame(dashboard_frame, fg_color="transparent")
        filter_container.pack(fill="x", padx=10, pady=5, anchor="nw")

        # --- เตรียมข้อมูลสำหรับ Dropdown ---
        self.thai_months = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]
        self.thai_month_map = {name: i + 1 for i, name in enumerate(self.thai_months)}
        current_year = datetime.now().year
        
        # --- Dropdown เลือกเดือน ---
        self.month_var = tk.StringVar(value="ทุกเดือน")
        month_options = ["ทุกเดือน"] + self.thai_months
        CTkLabel(filter_container, text="เดือน:").pack(side="left", padx=(10, 2))
        CTkOptionMenu(filter_container, variable=self.month_var, values=month_options).pack(side="left", padx=(0, 10))

        # --- Dropdown เลือกปี ---
        self.year_var = tk.StringVar(value=str(current_year))
        year_options = [str(y) for y in range(current_year, current_year - 5, -1)]
        CTkLabel(filter_container, text="ปี:").pack(side="left", padx=(10, 2))
        CTkOptionMenu(filter_container, variable=self.year_var, values=year_options).pack(side="left", padx=(0, 10))

        # --- ปุ่มสำหรับกดค้นหา ---
        CTkButton(filter_container, text="แสดงผล", command=self._update_manager_dashboard).pack(side="left", padx=10)

        # --- Frame สำหรับแสดงกราฟ (tk.Frame เพื่อให้ height propagate จากลูกได้) ---
        self.rejection_chart_frame = tk.Frame(dashboard_frame, bg=self.theme.get("bg", "#F8FAFC"),
                                              relief="flat", bd=0)
        self.rejection_chart_frame.pack(fill="x", padx=10, pady=10)

    def _update_manager_dashboard(self):
        for widget in self.rejection_chart_frame.winfo_children():
            widget.destroy()
        loading_label = CTkLabel(self.rejection_chart_frame, text="กำลังโหลดข้อมูล Dashboard...", font=CTkFont(size=18, slant="italic"), text_color="gray50")
        loading_label.pack(expand=True, pady=20)
        self.update_idletasks()
        
        try:
            # --- ดึงค่าจาก Dropdown ---
            selected_year_str = self.year_var.get()
            selected_month_str = self.month_var.get()

            # --- แปลงค่าเป็นตัวเลขสำหรับส่งเข้า Query ---
            year_to_query = int(selected_year_str)
            month_to_query = self.thai_month_map.get(selected_month_str, None) # ถ้าเลือก "ทุกเดือน" จะได้ None

            # --- เรียกใช้ฟังก์ชันดึงข้อมูลพร้อมกับส่งค่าที่เลือก ---
            rejection_data = self._get_rejection_summary(year=year_to_query, month=month_to_query)
            
            # --- สร้างกราฟจากข้อมูลที่ได้มา ---
            self._create_rejection_bar_chart(self.rejection_chart_frame, rejection_data)

        except Exception as e:
            messagebox.showerror("Error", f"เกิดข้อผิดพลาดในการอัปเดต Dashboard: {e}", parent=self)
        finally:
            if loading_label.winfo_exists():
                loading_label.destroy()
                
    def _get_rejection_summary(self, year, month):
        try:
            # Query ใหม่เพื่อนับจาก audit_log
            sql_where_clause = "WHERE log.action = 'PO Rejected' AND log.table_name = 'purchase_orders'"
            params = []

            if year:
                sql_where_clause += " AND EXTRACT(YEAR FROM log.timestamp::timestamp) = %s"
                params.append(year)
            
            if month:
                sql_where_clause += " AND EXTRACT(MONTH FROM log.timestamp::timestamp) = %s"
                params.append(month)

            # เราจะ JOIN กับ sales_users เพื่อเอาชื่อของ PU ที่เป็นคนทำ PO (เก็บไว้ใน user_info)
            query = f"""
                SELECT 
                    su.sale_name, 
                    COUNT(log.id) as rejection_count 
                FROM audit_log log
                JOIN sales_users su ON log.user_info = su.sale_key 
                {sql_where_clause}
                GROUP BY su.sale_name 
                ORDER BY rejection_count DESC
            """
            return pd.read_sql_query(query, self.pg_engine, params=tuple(params))

        except Exception as e:
            messagebox.showerror("Database Error", f"ไม่สามารถดึงข้อมูลสรุปการตีกลับได้: {e}", parent=self)
            return pd.DataFrame(columns=['sale_name', 'rejection_count'])
        
    def _create_rejection_bar_chart(self, parent_frame, data_df):
        if hasattr(self, 'rejection_chart_canvas') and self.rejection_chart_canvas: self.rejection_chart_canvas.get_tk_widget().destroy()
        for widget in parent_frame.winfo_children(): widget.destroy()
        if data_df.empty: CTkLabel(parent_frame, text="ไม่พบข้อมูลการตีกลับ", font=self.header_font).pack(expand=True, pady=20); return
        n = len(data_df)
        fig_h = max(2.2, min(3.2, n * 0.38 + 1.0))  # ~38px/แถว cap ที่ 320px
        fig = Figure(figsize=(8, fig_h), dpi=100, facecolor=self.theme["bg"])
        ax = fig.add_subplot(111)
        ax.set_facecolor(self.theme["bg"])
        colors = ['#e76f51', '#f4a261', '#e9c46a', '#2a9d8f', '#264653']
        bar_colors = [colors[i % len(colors)] for i in range(n)]
        bars = ax.barh(data_df['sale_name'], data_df['rejection_count'], color=bar_colors, height=0.6)
        ax.invert_yaxis()
        font_name = 'Tahoma'
        ax.set_xlabel('จำนวนครั้งที่ถูกตีกลับ', fontname=font_name, fontsize=12)
        ax.set_title('สรุปสถิติการตีกลับงาน (Rejected POs)', fontname=font_name, fontsize=16, weight="bold")
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        ax.tick_params(axis='y', labelsize=11, labelfontfamily=font_name)
        ax.xaxis.set_major_locator(MaxNLocator(integer=True))
        ax.set_xlim(left=0)
        for bar in bars:
            width = bar.get_width()
            ax.text(width + 0.1, bar.get_y() + bar.get_height() / 2, f'{int(width)}', va='center', fontname=font_name)
        try:
            fig.tight_layout(pad=1.2)
        except Exception:
            fig.subplots_adjust(left=0.25, right=0.92, top=0.88, bottom=0.14)
        canvas = FigureCanvasTkAgg(fig, master=parent_frame)
        canvas.draw()
        pixel_h = int(fig_h * 100)
        # บังคับ parent_frame (tk.Frame) ให้สูงพอ แล้ว canvas fill เต็ม
        parent_frame.configure(height=pixel_h + 20)
        parent_frame.pack_propagate(False)
        w = canvas.get_tk_widget()
        w.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=5)
        self.rejection_chart_canvas = canvas
        

    # =========================================================================
    #  REJECTION DASHBOARD TAB
    # =========================================================================

    def _create_rejection_dashboard_tab(self, parent_tab):
        parent_tab.grid_columnconfigure(0, weight=1)
        parent_tab.grid_rowconfigure(1, weight=1)

        filter_bar = CTkFrame(parent_tab, fg_color="transparent")
        filter_bar.grid(row=0, column=0, sticky="ew", padx=15, pady=(8, 4))

        self._rd_months = ["มกราคม","กุมภาพันธ์","มีนาคม","เมษายน","พฤษภาคม","มิถุนายน",
                           "กรกฎาคม","สิงหาคม","กันยายน","ตุลาคม","พฤศจิกายน","ธันวาคม"]
        self._rd_month_map = {n: i+1 for i, n in enumerate(self._rd_months)}
        cur_year = datetime.now().year

        self.rd_month_var   = tk.StringVar(value="ทุกเดือน")
        self.rd_year_var    = tk.StringVar(value=str(cur_year))
        self._rd_person_var = tk.StringVar(value="ทุกคน")

        CTkLabel(filter_bar, text="เดือน:").pack(side="left", padx=(0,3))
        CTkOptionMenu(filter_bar, variable=self.rd_month_var,
                      values=["ทุกเดือน"]+self._rd_months, width=125).pack(side="left", padx=(0,8))
        CTkLabel(filter_bar, text="ปี:").pack(side="left", padx=(0,3))
        CTkOptionMenu(filter_bar, variable=self.rd_year_var,
                      values=[str(y) for y in range(cur_year, cur_year-5, -1)],
                      width=85).pack(side="left", padx=(0,8))
        CTkButton(filter_bar, text="🔍 โหลด", width=90,
                  command=self._rd_load_all).pack(side="left", padx=(0,16))
        CTkLabel(filter_bar, text="|", text_color="gray60").pack(side="left", padx=(0,10))
        CTkLabel(filter_bar, text="👤 ดูเฉพาะ:").pack(side="left", padx=(0,4))
        self._rd_person_menu = CTkOptionMenu(
            filter_bar, variable=self._rd_person_var,
            values=["ทุกคน"], width=175,
            command=lambda _: self._rd_draw_person_filtered()
        )
        self._rd_person_menu.pack(side="left", padx=(0,4))
        CTkLabel(filter_bar, text="  💡 คลิก bar 'อื่นๆ (รวม)' เพื่อดูรายละเอียด",
                 font=CTkFont(size=11), text_color="gray60").pack(side="left", padx=(12,0))

        self._rd_tabview = CTkTabview(parent_tab, corner_radius=8)
        self._rd_tabview.grid(row=1, column=0, padx=15, pady=(0,10), sticky="nsew")

        self._rd_tab_ov = self._rd_tabview.add("📊 ภาพรวมทีม")
        self._rd_tab_pu = self._rd_tabview.add("👤 รายบุคคล")
        self._rd_tab_rs = self._rd_tabview.add("📋 ตามเหตุผล")

        for t in [self._rd_tab_ov, self._rd_tab_pu, self._rd_tab_rs]:
            t.grid_columnconfigure(0, weight=1)
            t.grid_rowconfigure(0, weight=1)

        self._rd_frame_ov = CTkScrollableFrame(self._rd_tab_ov)
        self._rd_frame_ov.grid(row=0, column=0, sticky="nsew")
        self._rd_frame_ov.grid_columnconfigure(0, weight=1)

        self._rd_frame_pu = CTkScrollableFrame(self._rd_tab_pu)
        self._rd_frame_pu.grid(row=0, column=0, sticky="nsew")
        self._rd_frame_pu.grid_columnconfigure(0, weight=1)

        self._rd_frame_rs = CTkScrollableFrame(self._rd_tab_rs)
        self._rd_frame_rs.grid(row=0, column=0, sticky="nsew")
        self._rd_frame_rs.grid_columnconfigure(0, weight=1)

        self._rd_cv = {}
        self._rd_cached_person      = None
        self._rd_cached_reason_map  = {}
        self._rd_cached_total_po    = 0
        self._rd_cached_total_rej   = 0
        self._rd_others_detail      = {}
        self._rd_others_per_person  = {}
        self.after(300, self._rd_load_all)

    # ── Popup ─────────────────────────────────────────────────────────────────

    def _rd_show_others_popup(self, detail_dict: dict, title="รายละเอียด 'อื่นๆ' ทั้งหมด"):
        if not detail_dict:
            messagebox.showinfo("ไม่พบข้อมูล", "ไม่มีรายการ 'อื่นๆ'", parent=self); return

        popup = CTkToplevel(self)
        popup.title(title)
        popup.geometry("560x480")
        popup.transient(self); popup.grab_set()
        popup.grid_columnconfigure(0, weight=1)
        popup.grid_rowconfigure(1, weight=1)

        CTkLabel(popup, text=title,
                 font=CTkFont(size=15, weight="bold")).grid(row=0, column=0, padx=20, pady=(15,6))

        scroll = CTkScrollableFrame(popup)
        scroll.grid(row=1, column=0, padx=15, pady=(0,6), sticky="nsew")
        scroll.grid_columnconfigure(1, weight=1)

        dot_colors = ["#EF4444","#F59E0B","#8B5CF6","#3B82F6","#10B981",
                      "#EC4899","#6366F1","#14B8A6","#F97316","#84CC16"]
        total = sum(detail_dict.values())
        sorted_items = sorted(detail_dict.items(), key=lambda x: x[1], reverse=True)

        for i, (reason, cnt) in enumerate(sorted_items):
            pct  = round(cnt / total * 100, 1) if total > 0 else 0
            dot_color = dot_colors[i % len(dot_colors)]

            # ── row ──
            row_f = CTkFrame(scroll, fg_color="transparent")
            row_f.grid(row=i, column=0, columnspan=3, sticky="ew", padx=4, pady=2)
            row_f.grid_columnconfigure(1, weight=1)

            # dot
            dot = CTkFrame(row_f, fg_color=dot_color, width=10, height=10, corner_radius=5)
            dot.grid(row=0, column=0, padx=(4, 8), pady=8)

            # reason text
            CTkLabel(row_f, text=reason, font=CTkFont(size=12),
                     text_color="#1F2937", anchor="w",
                     wraplength=360).grid(row=0, column=1, sticky="ew", padx=(0,8), pady=6)

            # count badge
            badge = CTkFrame(row_f, fg_color=dot_color, corner_radius=12)
            badge.grid(row=0, column=2, padx=(0,6), pady=6)
            CTkLabel(badge, text=f"{cnt} ครั้ง  {pct}%",
                     font=CTkFont(size=11, weight="bold"),
                     text_color="white").pack(padx=10, pady=3)

            # divider (ยกเว้นแถวสุดท้าย)
            if i < len(sorted_items) - 1:
                div = CTkFrame(scroll, fg_color="#E5E7EB", height=1)
                div.grid(row=i*2+1, column=0, sticky="ew", padx=8)

        CTkLabel(popup, text=f"รวม {len(sorted_items)} รายการ  /  {total} ครั้ง",
                 font=CTkFont(size=11), text_color="gray60").grid(row=2, column=0, pady=(2,8))
        CTkButton(popup, text="ปิด", width=100,
                  command=popup.destroy).grid(row=3, column=0, pady=(0,15))

    # ── Data helpers ──────────────────────────────────────────────────────────

    def _rd_params(self):
        year  = int(self.rd_year_var.get())
        month = self._rd_month_map.get(self.rd_month_var.get(), None)
        return year, month

    def _rd_where(self, year, month, alias="log"):
        w = (f"WHERE {alias}.action = 'PO Rejected' "
             f"AND {alias}.table_name = 'purchase_orders'")
        p = []
        if year:  w += f" AND EXTRACT(YEAR  FROM {alias}.timestamp::timestamp) = %s"; p.append(year)
        if month: w += f" AND EXTRACT(MONTH FROM {alias}.timestamp::timestamp) = %s"; p.append(month)
        return w, p

    def _rd_group_reasons(self, counts: dict):
        preset = {}; others = {}
        for r, cnt in counts.items():
            if r.startswith("อื่นๆ:") or r.startswith("อื่นๆ :"):
                others[r] = cnt
            else:
                preset[r] = preset.get(r, 0) + cnt
        if others:
            preset["อื่นๆ (รวม)"] = sum(others.values())
        return preset, others

    def _rd_fetch_person(self, year, month):
        w, p = self._rd_where(year, month)
        q = f"""SELECT su.sale_name, COUNT(log.id) AS rejection_count
                FROM audit_log log
                JOIN sales_users su ON log.user_info = su.sale_key
                {w} GROUP BY su.sale_name ORDER BY rejection_count DESC"""
        try:    return pd.read_sql_query(q, self.pg_engine, params=tuple(p))
        except: return pd.DataFrame(columns=["sale_name","rejection_count"])

    def _rd_build_reason_data(self, year, month):
        w, p = self._rd_where(year, month)
        team_raw = {}; person_raw = {}; name_map = {}
        try:
            df = pd.read_sql_query(
                f"SELECT log.changes, log.user_info FROM audit_log log {w}",
                self.pg_engine, params=tuple(p))
            ndf = pd.read_sql_query("SELECT sale_key, sale_name FROM sales_users", self.pg_engine)
            name_map = dict(zip(ndf["sale_key"], ndf["sale_name"]))
            for _, row in df.iterrows():
                sname = name_map.get(row["user_info"], row["user_info"])
                try:
                    data = json.loads(row["changes"]) if isinstance(row["changes"], str) else (row["changes"] or {})
                    for r in str(data.get("reason","")).split(","):
                        r = r.strip()
                        if not r: continue
                        team_raw[r] = team_raw.get(r, 0) + 1
                        if sname not in person_raw: person_raw[sname] = {}
                        person_raw[sname][r] = person_raw[sname].get(r, 0) + 1
                except: pass
        except: pass

        team_grouped, others_detail = self._rd_group_reasons(team_raw)
        by_reason_df = pd.DataFrame(list(team_grouped.items()), columns=["reason","rejection_count"]) \
                       .sort_values("rejection_count", ascending=False).reset_index(drop=True) \
                       if team_grouped else pd.DataFrame(columns=["reason","rejection_count"])

        reason_map = {}; others_per_person = {}
        for sname, raw in person_raw.items():
            grouped, others = self._rd_group_reasons(raw)
            others_per_person[sname] = others
            reason_map[sname] = pd.DataFrame(list(grouped.items()), columns=["reason","rejection_count"]) \
                                 .sort_values("rejection_count", ascending=False).reset_index(drop=True)

        return by_reason_df, reason_map, others_detail, others_per_person

    def _rd_fetch_total_po(self, year, month):
        cl, p = "WHERE status != 'Draft'", []
        if year:  cl += " AND EXTRACT(YEAR  FROM timestamp::timestamp) = %s"; p.append(year)
        if month: cl += " AND EXTRACT(MONTH FROM timestamp::timestamp) = %s"; p.append(month)
        try:
            df = pd.read_sql_query(f"SELECT COUNT(id) AS total FROM purchase_orders {cl}",
                                   self.pg_engine, params=tuple(p))
            return int(df["total"].iloc[0])
        except: return 0

    def _rd_embed(self, fig, frame, key):
        old = self._rd_cv.get(key)
        if old:
            try: old.get_tk_widget().destroy()
            except: pass
        cv = FigureCanvasTkAgg(fig, master=frame)
        cv.draw(); cv.get_tk_widget().pack(fill="both", expand=True, padx=6, pady=6)
        self._rd_cv[key] = cv

    def _rd_make_hbar(self, df_r, total_for_pct, title, bg, fn, colors, others_detail=None):
        MAX_L = 30
        df_r  = df_r.copy()
        df_r["label"] = df_r["reason"].apply(
            lambda x: ("⚠️ " if x == "อื่นๆ (รวม)" else "") + (x if len(x) <= MAX_L else x[:MAX_L]+"..."))
        n = len(df_r); vals = df_r["rejection_count"].values
        fig_h = max(4.5, n*0.52+2.2)
        fig = Figure(figsize=(10, fig_h), dpi=96, facecolor=bg)
        ax  = fig.add_subplot(111); ax.set_facecolor(bg)
        bar_colors = ["#9CA3AF" if r == "อื่นๆ (รวม)" else colors[i%len(colors)]
                      for i, r in enumerate(df_r["reason"])]
        bars = ax.barh(df_r["label"], vals, color=bar_colors, height=0.58)
        ax.invert_yaxis(); max_v = max(vals)
        ax.set_xlim(0, max_v*1.65); ax.xaxis.set_major_locator(MaxNLocator(integer=True))
        for bar, v, r in zip(bars, vals, df_r["reason"]):
            pct    = round(v/total_for_pct*100,1) if total_for_pct > 0 else 0
            is_oth = r == "อื่นๆ (รวม)"
            suffix = "  ← คลิกดูรายละเอียด" if is_oth else ""
            ax.text(v+max_v*0.02, bar.get_y()+bar.get_height()/2,
                    f"{int(v)} ครั้ง  ({pct}%){suffix}",
                    va="center", fontname=fn, fontsize=10,
                    color="#DC2626" if is_oth else "#1f2937")
        ax.set_xlabel("จำนวนครั้ง", fontname=fn, fontsize=12)
        ax.set_title(title, fontname=fn, fontsize=13, weight="bold")
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
        ax.tick_params(axis="y", labelsize=10.5, labelfontfamily=fn)
        fig.tight_layout(pad=2.5)

        if others_detail:
            reasons_list = list(df_r["reason"])
            if "อื่นๆ (รวม)" in reasons_list:
                oth_idx = reasons_list.index("อื่นๆ (รวม)")
                oth_bar = bars[oth_idx]
                def on_click(event, _bar=oth_bar, _ax=ax, _det=dict(others_detail)):
                    if event.inaxes != _ax or event.ydata is None: return
                    y0 = _bar.get_y(); y1 = y0 + _bar.get_height()
                    if min(y0,y1) <= event.ydata <= max(y0,y1):
                        self._rd_show_others_popup(_det)
                fig.canvas.mpl_connect("button_press_event", on_click)
        return fig

    # ── Load ──────────────────────────────────────────────────────────────────

    def _rd_load_all(self):
        year, month = self._rd_params()
        by_person   = self._rd_fetch_person(year, month)
        by_reason, reason_map, others_detail, others_per_person = self._rd_build_reason_data(year, month)
        total_po    = self._rd_fetch_total_po(year, month)
        total_rej   = int(by_person["rejection_count"].sum()) if not by_person.empty else 0
        rej_pct     = round(total_rej/total_po*100, 2) if total_po > 0 else 0.0

        self._rd_cached_person     = by_person
        self._rd_cached_reason_map = reason_map
        self._rd_cached_total_po   = total_po
        self._rd_cached_total_rej  = total_rej
        self._rd_others_detail     = others_detail
        self._rd_others_per_person = others_per_person

        names = ["ทุกคน"] + list(by_person["sale_name"]) if not by_person.empty else ["ทุกคน"]
        self._rd_person_var.set("ทุกคน"); self._rd_person_menu.configure(values=names)

        self._rd_draw_overview(by_person, by_reason, total_po, total_rej, rej_pct)
        self._rd_draw_person_filtered()
        self._rd_draw_reason(by_reason, total_rej)

    # ── Tab 1: ภาพรวมทีม ─────────────────────────────────────────────────────

    def _rd_draw_overview(self, by_person, by_reason, total_po, total_rej, rej_pct):
        frame = self._rd_frame_ov
        for w in frame.winfo_children(): w.destroy()
        fn = "Tahoma"; bg = self.theme.get("bg","#F8FAFC")
        colors_p = ["#e76f51","#f4a261","#e9c46a","#2a9d8f","#264653"]
        colors_r = ["#4361ee","#3a86ff","#48cae4","#0096c7","#023e8a",
                    "#7b2d8b","#e76f51","#f4a261","#e9c46a","#2a9d8f"]

        kpi_row = CTkFrame(frame, fg_color="transparent")
        kpi_row.pack(fill="x", padx=10, pady=(8,4))
        for title, val, color in [
            ("📦 PO ทั้งหมด",     f"{total_po:,} ใบ",     "#3B82F6"),
            ("🔴 ตีกลับทั้งหมด",  f"{total_rej:,} ครั้ง", "#EF4444"),
            ("📈 อัตราตีกลับทีม", f"{rej_pct:.2f}%",      "#F59E0B"),
            ("👥 PU ที่มีตีกลับ", f"{len(by_person)} คน", "#8B5CF6"),
        ]:
            card = CTkFrame(kpi_row, fg_color=color, corner_radius=10)
            card.pack(side="left", padx=8, pady=4, fill="both", expand=True)
            CTkLabel(card, text=title, font=CTkFont(size=12), text_color="white").pack(pady=(10,2))
            CTkLabel(card, text=val,   font=CTkFont(size=22,weight="bold"), text_color="white").pack(pady=(0,10))

        if not by_person.empty:
            n = len(by_person); vals = by_person["rejection_count"].values
            fig1 = Figure(figsize=(max(6, n*1.6), 4.5), dpi=96, facecolor=bg)
            ax1  = fig1.add_subplot(111); ax1.set_facecolor(bg)
            bars = ax1.bar(by_person["sale_name"], vals,
                           color=[colors_p[i%len(colors_p)] for i in range(n)], width=0.5)
            max_v = max(vals); ax1.set_ylim(0, max_v*1.4)
            for bar, v in zip(bars, vals):
                pct = round(v/total_po*100,1) if total_po>0 else 0
                ax1.text(bar.get_x()+bar.get_width()/2, v+max_v*0.02,
                         f"{int(v)} ครั้ง ({pct}%)", ha="center", va="bottom", fontname=fn, fontsize=10.5)
            ax1.set_ylabel("จำนวนครั้งที่ถูกตีกลับ", fontname=fn, fontsize=11)
            ax1.set_title("การตีกลับ รายบุคคล", fontname=fn, fontsize=13, weight="bold")
            ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)
            ax1.tick_params(axis="x", labelsize=11, labelfontfamily=fn)
            ax1.yaxis.set_major_locator(MaxNLocator(integer=True))
            fig1.tight_layout(pad=2.0)
            self._rd_embed(fig1, frame, "ov_p")

        if not by_reason.empty:
            fig2 = self._rd_make_hbar(by_reason, total_rej,
                                      "การตีกลับ ตามเหตุผล", bg, fn, colors_r, self._rd_others_detail)
            self._rd_embed(fig2, frame, "ov_r")

    # ── Tab 2: รายบุคคล ──────────────────────────────────────────────────────

    def _rd_draw_person_filtered(self):
        frame = self._rd_frame_pu
        for w in frame.winfo_children(): w.destroy()
        fn = "Tahoma"; bg = self.theme.get("bg","#F8FAFC")
        by_person  = self._rd_cached_person; total_po = self._rd_cached_total_po
        total_rej  = self._rd_cached_total_rej; reason_map = self._rd_cached_reason_map
        selected   = self._rd_person_var.get()
        colors_p   = ["#e76f51","#f4a261","#e9c46a","#2a9d8f","#264653"]
        colors_r   = ["#4361ee","#3a86ff","#48cae4","#0096c7","#023e8a",
                      "#7b2d8b","#e76f51","#f4a261","#e9c46a","#2a9d8f"]

        if by_person is None or by_person.empty:
            CTkLabel(frame, text="ไม่พบข้อมูล", text_color="gray50").pack(pady=40); return

        if selected == "ทุกคน":
            n = len(by_person); vals = by_person["rejection_count"].values; avg = total_rej/n if n>0 else 0
            fig = Figure(figsize=(max(7, n*1.7), 5.5), dpi=96, facecolor=bg)
            ax  = fig.add_subplot(111); ax.set_facecolor(bg)
            bars = ax.bar(by_person["sale_name"], vals,
                          color=[colors_p[i%len(colors_p)] for i in range(n)], width=0.5)
            ax.axhline(avg, color="#DC2626", linestyle="--", linewidth=1.5, label=f"ค่าเฉลี่ย {avg:.1f} ครั้ง")
            ax.legend(prop={"family":fn,"size":10})
            max_v = max(vals); ax.set_ylim(0, max_v*1.45)
            for bar, v in zip(bars, vals):
                pr = round(v/total_rej*100,1) if total_rej>0 else 0
                pp = round(v/total_po*100,2) if total_po>0 else 0
                ax.text(bar.get_x()+bar.get_width()/2, v+max_v*0.015,
                        f"{int(v)} ครั้ง | {pr}% | {pp}% ของ PO",
                        ha="center", va="bottom", fontname=fn, fontsize=9.5)
            ax.set_ylabel("จำนวนครั้งที่ถูกตีกลับ", fontname=fn, fontsize=12)
            ax.set_title(f"สถิติการตีกลับ รายบุคคล  —  รวม {total_rej} ครั้ง / PO ส่ง {total_po} ใบ",
                         fontname=fn, fontsize=13, weight="bold")
            ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
            ax.tick_params(axis="x", labelsize=11, labelfontfamily=fn)
            ax.yaxis.set_major_locator(MaxNLocator(integer=True))
            fig.tight_layout(pad=2.5); self._rd_embed(fig, frame, "pu")
        else:
            row = by_person[by_person["sale_name"]==selected]
            person_rej = int(row["rejection_count"].iloc[0]) if not row.empty else 0
            pct_of_rej = round(person_rej/total_rej*100,1) if total_rej>0 else 0
            pct_of_po  = round(person_rej/total_po*100,2) if total_po>0 else 0
            df_r = reason_map.get(selected, pd.DataFrame(columns=["reason","rejection_count"]))
            person_others = self._rd_others_per_person.get(selected, {})

            kpi_row = CTkFrame(frame, fg_color="transparent")
            kpi_row.pack(fill="x", padx=10, pady=(8,6))
            for title, val, color in [
                ("🔴 ถูกตีกลับ",       f"{person_rej} ครั้ง",  "#EF4444"),
                ("📊 สัดส่วนในทีม",     f"{pct_of_rej:.1f}%",   "#8B5CF6"),
                ("📦 % ต่อ PO ที่ส่ง",  f"{pct_of_po:.2f}%",    "#F59E0B"),
                ("📋 เหตุผลที่พบ",       f"{len(df_r)} ประเภท",  "#3B82F6"),
            ]:
                card = CTkFrame(kpi_row, fg_color=color, corner_radius=10)
                card.pack(side="left", padx=8, pady=4, fill="both", expand=True)
                CTkLabel(card, text=title, font=CTkFont(size=12), text_color="white").pack(pady=(10,2))
                CTkLabel(card, text=val,   font=CTkFont(size=20,weight="bold"), text_color="white").pack(pady=(0,10))

            if df_r.empty:
                CTkLabel(frame, text="ไม่พบข้อมูลเหตุผล", text_color="gray50").pack(pady=20); return
            fig = self._rd_make_hbar(df_r, person_rej,
                                     f"เหตุผลการตีกลับของ {selected}  —  รวม {person_rej} ครั้ง",
                                     bg, fn, colors_r, person_others or None)
            self._rd_embed(fig, frame, "pu")

    # ── Tab 3: ตามเหตุผล ─────────────────────────────────────────────────────

    def _rd_draw_reason(self, by_reason, total_rej):
        frame = self._rd_frame_rs
        for w in frame.winfo_children(): w.destroy()
        fn = "Tahoma"; bg = self.theme.get("bg","#F8FAFC")
        if by_reason.empty:
            CTkLabel(frame, text="ไม่พบข้อมูล", text_color="gray50").pack(pady=40); return
        colors_r = ["#4361ee","#3a86ff","#48cae4","#0096c7","#023e8a",
                    "#7b2d8b","#e76f51","#f4a261","#e9c46a","#2a9d8f"]
        fig = self._rd_make_hbar(by_reason, total_rej,
                                 f"สถิติการตีกลับ ตามเหตุผล  —  รวม {total_rej} ครั้ง",
                                 bg, fn, colors_r, self._rd_others_detail)
        self._rd_embed(fig, frame, "rs")

    # =========================================================================
    #  END REJECTION DASHBOARD
    # =========================================================================

    def _create_pending_list_view(self, parent_tab):
        container = CTkFrame(parent_tab) # <-- ใช้ parent_tab
        container.grid(row=1, column=0, padx=10, pady=10, sticky="nsew") # <-- แก้ไข row เป็น 1
        container.grid_columnconfigure(0, weight=1)
        container.grid_rowconfigure(3, weight=1)

        # --- ส่วนของช่องค้นหา ---
        search_frame = CTkFrame(container, fg_color="transparent")
        search_frame.grid(row=0, column=0, padx=10, pady=(5, 5), sticky="ew")
        
        self.search_entry = CTkEntry(search_frame, placeholder_text="🔍 ค้นหาจาก SO, PO, หรือชื่อซัพพลายเออร์...")
        self.search_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))

        # --- เพิ่ม 2 บรรทัดนี้ ---
        self.search_entry.bind("<Return>", self._filter_pending_list)
        self.search_entry.bind("<KP_Enter>", self._filter_pending_list) # สำหรับ Enter บน Numpad
        
        search_button = CTkButton(search_frame, text="ค้นหา", width=100, command=self._filter_pending_list)
        search_button.pack(side="left", padx=(0, 5))
        
        clear_button = CTkButton(search_frame, text="ล้างค่า", width=100, fg_color="gray", command=self._clear_search)
        clear_button.pack(side="left")

        # --- ส่วนของ Pagination ---
        pagination_frame = CTkFrame(container, fg_color="transparent")
        pagination_frame.grid(row=1, column=0, padx=10, pady=5, sticky="ew")

        self.prev_button = CTkButton(pagination_frame, text="<< หน้าก่อนหน้า", command=self._prev_page, state="disabled")
        self.prev_button.pack(side="left")

        self.page_label = CTkLabel(pagination_frame, text="Page 1 / 1")
        self.page_label.pack(side="left", expand=True)

        self.next_button = CTkButton(pagination_frame, text="หน้าถัดไป >>", command=self._next_page, state="disabled")
        self.next_button.pack(side="right")
        
        # --- ส่วน Extend SLA Approval (amber) ---
        self.extend_section = CTkFrame(container, fg_color="#FEF3C7", corner_radius=10,
                                       border_width=1, border_color="#F59E0B")
        # ไม่ grid ตอนนี้ — จะแสดง/ซ่อนใน _build_extend_section()
        self.extend_section.grid_columnconfigure(0, weight=1)

        # --- ส่วนของ Scrollable Frame ---
        self.main_frame = CTkScrollableFrame(container, label_text="รายการที่รอการอนุมัติ (Grouped by SO)")
        self.main_frame.grid(row=3, column=0, padx=0, pady=0, sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=1)
        
    def _load_pending_pos(self):
        """(เวอร์ชันแก้ไข + Debug) โหลดข้อมูล PO พร้อมชื่อเจ้าของ SO"""
        try:
            print(f"DEBUG: Loading Pending POs for User Role: '{self.user_role}'")
            
            # Base Query: เพิ่มการ JOIN ไปหา sales_users เพื่อเอาชื่อเจ้าของ SO
            base_query = """
                SELECT 
                    po.id, po.timestamp, po.user_key, po.so_number, po.po_number, 
                    po.supplier_name, po.grand_total, po.approval_status, po.approver_manager1_key,
                    u.sale_name AS so_owner
                FROM purchase_orders po
                LEFT JOIN commissions c ON po.so_number = c.so_number AND c.is_active = 1
                LEFT JOIN sales_users u ON c.sale_key = u.sale_key
            """
            
            where_clause = ""
            
            # ปรับเงื่อนไข Role ให้ครอบคลุมมากขึ้น
            if self.user_role in ('Purchasing Manager', 'Manager'):
                # บางระบบอาจใช้ 'Manager' เฉยๆ หรือ 'Purchasing Manager'
                where_clause = "WHERE po.status = 'Pending Approval' AND po.approval_status IN ('Pending Mgr 1', 'Pending Mgr 2')"
            elif self.user_role == 'Director':
                where_clause = "WHERE po.status = 'Pending Approval' AND po.approval_status = 'Pending Director'"
            else:
                print(f"WARNING: Unknown Role '{self.user_role}'. No POs will be loaded.")
            
            if where_clause:
                final_query = f"{base_query} {where_clause} ORDER BY po.timestamp ASC"
                print(f"DEBUG: Executing Query -> {final_query}")
                self.all_pending_df = pd.read_sql_query(final_query, self.app_container.pg_engine)
                print(f"DEBUG: Found {len(self.all_pending_df)} records.")
            else:
                self.all_pending_df = pd.DataFrame()

            self._build_extend_section()
            self._filter_pending_list()

        except Exception as e:
            messagebox.showerror("Database Error", f"ไม่สามารถโหลดข้อมูล PO ที่รออนุมัติได้: {e}", parent=self)
            traceback.print_exc()
            self.all_pending_df = pd.DataFrame()
            self._populate_pending_list(self.all_pending_df)
            
    # =========================================================================
    #  SLA EXTEND APPROVAL SECTION
    # =========================================================================

    def _build_extend_section(self):
        """โหลดรายการ Extend 2 ที่รออนุมัติ และแสดง/ซ่อน section สีส้ม"""
        # ล้าง widgets เดิม
        for w in self.extend_section.winfo_children():
            w.destroy()

        conn = None
        try:
            conn = self.app_container.get_connection()
            with conn.cursor() as cur:
                cur.execute("""
                    SELECT e.id, e.so_number, e.requested_by, e.added_minutes,
                           e.reason, e.reason_other,
                           s.temp
                    FROM   sla_extend e
                    LEFT JOIN sla_benchmark s ON s.so_number = e.so_number
                    WHERE  e.status = 'pending'
                    ORDER  BY e.id ASC
                """)
                rows = cur.fetchall()
        except Exception as exc:
            print("extend_section load error:", exc)
            rows = []
        finally:
            if conn:
                self.app_container.release_connection(conn)

        if not rows:
            # ซ่อน section ถ้าไม่มีรายการ
            self.extend_section.grid_remove()
            return

        # แสดง section
        self.extend_section.grid(row=2, column=0, padx=10, pady=(0, 6), sticky="ew")

        # Header (พร้อมปุ่ม toggle)
        hdr = CTkFrame(self.extend_section, fg_color="transparent")
        hdr.pack(fill="x", padx=10, pady=(6, 2))

        self._extend_collapsed = getattr(self, "_extend_collapsed", False)

        toggle_text = "▲ ซ่อน" if not self._extend_collapsed else "▼ แสดง"
        toggle_btn = CTkButton(hdr, text=toggle_text, width=70, height=24,
                               font=CTkFont(size=11),
                               fg_color="#F59E0B", hover_color="#D97706",
                               text_color="white")
        toggle_btn.pack(side="right", padx=(0, 4))

        CTkLabel(hdr,
                 text=f"  รายการขอขยาย SLA ที่รออนุมัติ  ({len(rows)} รายการ)",
                 font=CTkFont(size=13, weight="bold"),
                 text_color="#92400E").pack(side="left")

        # Scroll area สำหรับแถวรายการ (จำกัดความสูง 160px)
        scroll_area = CTkScrollableFrame(self.extend_section,
                                         fg_color="transparent",
                                         height=160)
        if not self._extend_collapsed:
            scroll_area.pack(fill="x", padx=6, pady=(0, 6))
        scroll_area.grid_columnconfigure(0, weight=1)

        def _toggle():
            self._extend_collapsed = not self._extend_collapsed
            if self._extend_collapsed:
                scroll_area.pack_forget()
                toggle_btn.configure(text="▼ แสดง")
            else:
                scroll_area.pack(fill="x", padx=6, pady=(0, 6))
                toggle_btn.configure(text="▲ ซ่อน")

        toggle_btn.configure(command=_toggle)

        # แต่ละแถว
        for ext_id, so_no, req_by, added_min, reason, reason_other, temp in rows:
            reason_text = reason_other if reason == "อื่นๆ" and reason_other else reason

            row_frame = CTkFrame(scroll_area, fg_color="#FFFBEB",
                                 corner_radius=8, border_width=1, border_color="#FCD34D")
            row_frame.pack(fill="x", padx=4, pady=3)
            row_frame.grid_columnconfigure(0, weight=1)

            info = CTkFrame(row_frame, fg_color="transparent")
            info.grid(row=0, column=0, padx=10, pady=5, sticky="w")

            temp_str = temp or "-"

            CTkLabel(info,
                     text=f"SO: {so_no}   |   Temp: {temp_str}   |   ขอ +{added_min} นาที   |   โดย: {req_by}",
                     font=CTkFont(size=12, weight="bold"),
                     text_color="#78350F").pack(anchor="w")
            CTkLabel(info,
                     text=f"เหตุผล: {reason_text}",
                     font=CTkFont(size=11),
                     text_color="#92400E").pack(anchor="w")

            btn_frame = CTkFrame(row_frame, fg_color="transparent")
            btn_frame.grid(row=0, column=1, padx=10, pady=5, sticky="e")

            CTkButton(btn_frame,
                      text="อนุมัติ", width=90, height=28,
                      font=CTkFont(size=12),
                      fg_color="#16A34A", hover_color="#15803D",
                      command=lambda eid=ext_id, sno=so_no, am=added_min: self._action_extend(eid, sno, am, "approved")
                      ).pack(side="left", padx=(0, 6))

            CTkButton(btn_frame,
                      text="ปฏิเสธ", width=90, height=28,
                      font=CTkFont(size=12),
                      fg_color="#DC2626", hover_color="#B91C1C",
                      command=lambda eid=ext_id, sno=so_no, am=added_min: self._action_extend(eid, sno, am, "rejected")
                      ).pack(side="left")

    def _action_extend(self, extend_id: int, so_number: str, added_min: int, action: str):
        """อนุมัติ หรือ ปฏิเสธ Extend 2"""
        action_th = "อนุมัติ" if action == "approved" else "ปฏิเสธ"
        if not messagebox.askyesno(
            f"{action_th}การขยาย SLA",
            f"{action_th}การขอขยาย +{added_min} นาที\nสำหรับ SO: {so_number} ?",
            parent=self
        ):
            return

        conn = None
        try:
            conn = self.app_container.get_connection()
            with conn.cursor() as cur:
                cur.execute("""
                    UPDATE sla_extend
                    SET    status=%s, approved_by=%s, approved_at=NOW()
                    WHERE  id=%s
                """, (action, self.user_key, extend_id))
            conn.commit()
            messagebox.showinfo("สำเร็จ",
                                f"{action_th}การขยาย SLA สำหรับ SO: {so_number} เรียบร้อยแล้ว",
                                parent=self)
            self._build_extend_section()       # รีเฟรช section
        except Exception as exc:
            messagebox.showerror("Error", f"เกิดข้อผิดพลาด: {exc}", parent=self)
        finally:
            if conn:
                self.app_container.release_connection(conn)

    # =========================================================================
    #  END SLA EXTEND APPROVAL SECTION
    # =========================================================================

    def _populate_pending_list(self, df_to_show):
        """(เวอร์ชันแก้ไข) แสดงรายการโดยจัดกลุ่มตาม SO และแสดงชื่อเจ้าของ"""
        for widget in self.main_frame.winfo_children(): widget.destroy()
        self.so_cards.clear(); self.po_cards.clear()

        if df_to_show.empty:
            CTkLabel(self.main_frame, text="ไม่พบรายการที่รอการอนุมัติ").pack(pady=20)
            self.approve_all_button.configure(text="อนุมัติทุกรายการที่ค้างอยู่ (0)", state="disabled")
            self.page_label.configure(text="Page 1 / 1")
            self.prev_button.configure(state="disabled")
            self.next_button.configure(state="disabled")
            return
        
        # จัดการค่า NaN ใน so_owner ก่อน Group
        df_display = df_to_show.copy() 

        if 'so_owner' in df_display.columns:
            df_display['so_owner'] = df_display['so_owner'].fillna('Unknown')
        else:
            df_display['so_owner'] = 'Unknown'
        
        # --- Logic การแบ่งหน้า (Group โดย SO และ Owner) ---
        # แก้ไข: Group โดยทั้ง so_number และ so_owner เพื่อให้ดึงค่า so_owner มาใช้ได้
        grouped_so = df_display.groupby(['so_number', 'so_owner'], sort=False).size().reset_index(name='po_count')
        
        total_groups = len(grouped_so)
        total_pages = (total_groups + self.rows_per_page - 1) // self.rows_per_page
        start_index = self.current_page * self.rows_per_page
        end_index = start_index + self.rows_per_page
        
        # --- แสดงผลเฉพาะ SO ในหน้าปัจจุบัน ---
        for _, group_row in grouped_so.iloc[start_index:end_index].iterrows():
            # ส่งข้อมูลทั้งแถว (มี so_number, so_owner, po_count) ไปให้ฟังก์ชันสร้างการ์ด
            so_card = self._create_so_group_card(group_row)
            so_card.pack(fill="x", padx=10, pady=(10, 5))
            self.so_cards[group_row['so_number']] = so_card

        # --- อัปเดต UI (Pagination และปุ่มอนุมัติทั้งหมด) ---
        total_pending_count = len(df_to_show)
        self.approve_all_button.configure(text=f"อนุมัติทุกรายการที่ค้างอยู่ ({total_pending_count})", state="normal" if total_pending_count > 0 else "disabled")
        self.page_label.configure(text=f"Page {self.current_page + 1} / {max(1, total_pages)}")
        self.prev_button.configure(state="normal" if self.current_page > 0 else "disabled")
        self.next_button.configure(state="normal" if self.current_page < total_pages - 1 else "disabled")
              
    def _filter_pending_list(self, event=None):
        """(เวอร์ชันแก้ไข) กรองข้อมูล, รีเซ็ตหน้าเป็น 0, และวาด UI ใหม่"""
        search_term = self.search_entry.get().lower().strip()
        
        if self.all_pending_df is None:
            self.filtered_df = pd.DataFrame()
        elif not search_term:
            self.filtered_df = self.all_pending_df
        else:
            self.filtered_df = self.all_pending_df[
                self.all_pending_df['so_number'].str.lower().str.contains(search_term, na=False) |
                self.all_pending_df['po_number'].str.lower().str.contains(search_term, na=False) |
                self.all_pending_df['supplier_name'].str.lower().str.contains(search_term, na=False)
            ]
        
        # เมื่อมีการค้นหา ให้กลับไปที่หน้าแรกเสมอ
        self.current_page = 0
        self._populate_pending_list(self.filtered_df)

    def _toggle_po_details(self, so_number, detail_frame):
        # (ฟังก์ชันนี้แก้ไขเล็กน้อยเพื่อใช้ DataFrame ที่เก็บไว้)
        if detail_frame.winfo_viewable():
           detail_frame.pack_forget()
           return
    
        detail_frame.pack(fill="x", padx=10, pady=(0, 10))
        if not detail_frame.winfo_children():
            try:
                # กรอง PO เฉพาะของ SO นี้จาก DataFrame หลัก
                df_po = self.all_pending_df[self.all_pending_df['so_number'] == so_number]
                
                for _, row in df_po.iterrows():
                    po_id = row['id']
                    po_card = self._create_po_card_widget(detail_frame, row)
                    po_card.pack(fill="x", padx=20, pady=(2,5))
                    # เก็บ PO Card ไว้ใน Dictionary โดยใช้ po_id เป็น key
                    self.po_cards[po_id] = po_card
            except Exception as e:
                CTkLabel(detail_frame, text=f"Error loading PO details: {e}").pack()
            
    def _create_po_card_widget(self, parent, row_data, from_detail_window=False):
        card = CTkFrame(parent, border_width=1, corner_radius=10)
        card.grid_columnconfigure(0, weight=3)
        card.grid_columnconfigure(1, weight=1)
        
        info_frame = CTkFrame(card, fg_color="transparent")
        info_frame.grid(row=0, column=0, padx=10, pady=10, sticky="w")
        
        status_color = "#FB923C" if row_data['approval_status'] == 'Pending Mgr 1' else "#FACC15" if row_data['approval_status'] == 'Pending Mgr 2' else "#A855F7"
        
        # <<< START: แก้ไขจุดนี้ >>>
        # ดึงค่า grand_total มาใช้แสดงผลแทน total_cost
        grand_total = row_data.get('grand_total', 0) or 0
        
        CTkLabel(info_frame, text=f"PO: {row_data['po_number']}", font=self.header_font).pack(anchor="w")
        CTkLabel(info_frame, text=f"Supplier: {row_data['supplier_name']} | ยอดรวม: {grand_total:,.2f} บาท").pack(anchor="w")
        # <<< END >>>
        
        CTkLabel(info_frame, text=f"Status: {row_data['approval_status']}", text_color=status_color, font=CTkFont(weight="bold")).pack(anchor="w")
        CTkLabel(info_frame, text=f"Submitted by: {row_data['user_key']} at {pd.to_datetime(row_data['timestamp']).strftime('%Y-%m-%d %H:%M')}").pack(anchor="w")
        
        action_frame = CTkFrame(card, fg_color="transparent")
        action_frame.grid(row=0, column=1, padx=10, pady=10, sticky="e")
        
        approve_cmd = lambda d=row_data['id']: self._approve_po(d)
        reject_cmd = lambda d=row_data['id']: self._reject_po(d)
        
        CTkButton(action_frame, text="ดูรายละเอียด", width=120, command=lambda d=row_data['id']: self._view_details(d)).pack(fill="x", pady=2)
        CTkButton(action_frame, text="อนุมัติ", width=120, fg_color="#16A34A", hover_color="#15803D", command=approve_cmd).pack(fill="x", pady=2)
        CTkButton(action_frame, text="ปฏิเสธ", width=120, fg_color="#DC2626", hover_color="#B91C1C", command=reject_cmd).pack(fill="x", pady=2)
        
        return card
        
    # (ในไฟล์ purchasing_manager_screen.py)
# ให้นำฟังก์ชันนี้ไปวางทับของเดิม

    # (ในไฟล์ purchasing_manager_screen.py)
# ให้นำฟังก์ชันนี้ไปวางทับของเดิม

    # purchasing_manager_screen.py

    def _view_details(self, po_id):
     try: 
        # แก้ไขโดยการส่ง on_save_callback ไปแทน เพื่อให้หน้าจอ refresh ตัวเองหลัง HR แก้ไขข้อมูล
        self.app_container.show_purchase_detail_window(
            purchase_id=po_id,
            on_save_callback=self._load_data # <--- แก้ไขชื่อ parameter เป็น on_save_callback
        )
     except Exception as e: 
        messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถเปิดดูรายละเอียดได้: {e}", parent=self)

    def _create_notification(self, cursor, po_id, action_type, reason=""):
        try:
            cursor.execute("SELECT user_key, po_number FROM purchase_orders WHERE id = %s", (po_id,))
            po_info = cursor.fetchone()
            if po_info:
                user_to_notify, po_number = po_info[0], po_info[1]
                message = f"PO ของคุณ ({po_number}) ได้รับการอนุมัติแล้ว" if action_type == 'Approved' else f"PO ของคุณ ({po_number}) ถูกปฏิเสธ\nเหตุผล: {reason}"
                cursor.execute("INSERT INTO notifications (user_key_to_notify, message, related_po_id) VALUES (%s, %s, %s)", (user_to_notify, message, po_id))
        except Exception as e: print(f"Error creating notification: {e}")
        
    def _approve_all_for_so(self, so_number):
        if not messagebox.askyesno("ยืนยัน", f"คุณต้องการอนุมัติ PO ทุกใบสำหรับ SO: {so_number} ใช่หรือไม่?", parent=self):
            return
        
        conn = None
        approved_count = 0
        failed_pos = []
        try:
            conn = self.app_container.get_connection()
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                # 1. ดึง ID ของ PO ทั้งหมดที่รออนุมัติสำหรับ SO นี้
                # และสำหรับ Role ปัจจุบัน
                status_to_fetch = ()
                if self.user_role == 'Purchasing Manager':
                    status_to_fetch = ('Pending Mgr 1', 'Pending Mgr 2')
                elif self.user_role == 'Director':
                    status_to_fetch = ('Pending Director',)

                if not status_to_fetch:
                    messagebox.showerror("ผิดพลาด", "Role ของคุณไม่สามารถอนุมัติได้", parent=self)
                    return

                cursor.execute(
                    "SELECT id, approval_status, approver_manager1_key FROM purchase_orders WHERE so_number = %s AND approval_status IN %s",
                    (so_number, status_to_fetch)
                )
                po_list = cursor.fetchall()

                if not po_list:
                    messagebox.showinfo("ข้อมูลล่าสุด", "ไม่พบ PO ที่รอการอนุมัติสำหรับ SO นี้", parent=self)
                    return

                # 2. วนลูปเพื่ออนุมัติทีละใบ
                for po in po_list:
                    po_id = po['id']
                    # ตรวจสอบเงื่อนไขการอนุมัติซ้ำ (สำหรับ Mgr)
                    if self.user_role == 'Purchasing Manager' and po['approval_status'] == 'Pending Mgr 2' and po['approver_manager1_key'] == self.user_key:
                        failed_pos.append(po_id)
                        continue # ข้ามไปทำใบถัดไป

                    # สร้างการอนุมัติ (โค้ดส่วนนี้จะเหมือนใน _approve_po)
                    try:
                        self._approve_po(po_id, confirm=False) # ส่ง confirm=False เพื่อไม่ให้ถามซ้ำ
                        approved_count += 1
                    except Exception as e:
                        print(f"Failed to approve PO ID {po_id}: {e}")
                        failed_pos.append(po_id)
                
            # 3. แสดงผลสรุป
            success_message = f"อนุมัติ PO สำหรับ SO: {so_number} สำเร็จ {approved_count} รายการ"
            if failed_pos:
                success_message += f"\n\nเกิดข้อผิดพลาด {len(failed_pos)} รายการ (ID: {', '.join(map(str, failed_pos))})"
                messagebox.showwarning("อนุมัติสำเร็จบางส่วน", success_message, parent=self)
            else:
                messagebox.showinfo("สำเร็จ", success_message, parent=self)

            self._load_pending_pos() # Refresh หน้าจอหลัก

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("ผิดพลาด", f"ไม่สามารถอนุมัติทั้งหมดได้: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)

    def _approve_all_pending_pos(self):
        # ดึงจำนวน PO ที่ค้างอยู่จากปุ่ม
        current_pending_text = self.approve_all_button.cget("text")
        # ใช้ regular expression เพื่อดึงตัวเลขออกจาก string เช่น "อนุมัติ (15)" -> "15"
        import re
        match = re.search(r'\((\d+)\)', current_pending_text)
        if not match: return
        
        pending_count = int(match.group(1))

        if not messagebox.askyesno("ยืนยัน", f"คุณต้องการอนุมัติ PO ที่ค้างอยู่ทั้งหมด {pending_count} รายการใช่หรือไม่?\n(ระบบจะอนุมัติเฉพาะรายการที่คุณมีสิทธิ์)", icon="question", parent=self):
            return

        conn = None
        approved_count = 0
        failed_pos = []
        try:
            conn = self.app_container.get_connection()
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                # 1. ดึง ID ของ PO ทั้งหมดที่รออนุมัติสำหรับ Role ปัจจุบัน
                status_to_fetch = ()
                if self.user_role == 'Purchasing Manager':
                    status_to_fetch = ('Pending Mgr 1', 'Pending Mgr 2')
                elif self.user_role == 'Director':
                    status_to_fetch = ('Pending Director',)

                if not status_to_fetch:
                    messagebox.showerror("ผิดพลาด", "Role ของคุณไม่สามารถอนุมัติได้", parent=self)
                    return

                cursor.execute(
                    "SELECT id, approval_status, approver_manager1_key FROM purchase_orders WHERE approval_status IN %s",
                    (status_to_fetch,)
                )
                all_pending_pos = cursor.fetchall()
                
                # 2. วนลูปเพื่ออนุมัติทีละใบ
                for po in all_pending_pos:
                    po_id = po['id']
                    # ตรวจสอบเงื่อนไขการอนุมัติซ้ำ (สำหรับ Mgr)
                    if self.user_role == 'Purchasing Manager' and po['approval_status'] == 'Pending Mgr 2' and po['approver_manager1_key'] == self.user_key:
                        failed_pos.append(po_id)
                        continue

                    try:
                        self._approve_po(po_id, confirm=False)
                        approved_count += 1
                    except Exception as e:
                        print(f"Failed to bulk approve PO ID {po_id}: {e}")
                        failed_pos.append(po_id)
            
            # 3. แสดงผลสรุป
            success_message = f"อนุมัติ PO สำเร็จ {approved_count} รายการ"
            if failed_pos:
                success_message += f"\n\nเกิดข้อผิดพลาด/ข้ามการอนุมัติ {len(failed_pos)} รายการ (ID: {', '.join(map(str, failed_pos))})"
                messagebox.showwarning("อนุมัติสำเร็จบางส่วน", success_message, parent=self)
            else:
                messagebox.showinfo("สำเร็จ", success_message, parent=self)

            self._load_pending_pos() # Refresh หน้าจอหลัก

        except Exception as e:
            if conn: conn.rollback()
            messagebox.showerror("ผิดพลาด", f"ไม่สามารถอนุมัติทั้งหมดได้: {e}", parent=self)
            traceback.print_exc()
        finally:
            if conn: self.app_container.release_connection(conn)
        
    def _load_data(self):
        # Debounce — ยุบการเรียกซ้ำภายใน 500ms ให้เหลือครั้งเดียว
        if hasattr(self, "_load_data_job") and self._load_data_job:
            self.after_cancel(self._load_data_job)
        self._load_data_job = self.after(500, self._do_load_data)

    def _do_load_data(self):
        self._load_data_job = None
        if not self.winfo_exists():
            return
        self._update_manager_dashboard()
        self._load_pending_pos()

    def _check_and_complete_so(self, so_number):
        if not so_number:
            return
        
        conn = self.app_container.get_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("""
                    SELECT COUNT(id) FROM purchase_orders 
                    WHERE so_number = %s AND status NOT IN ('Draft', 'Rejected')
                """, (so_number,))
                total_pos = cursor.fetchone()[0]

                cursor.execute("""
                    SELECT COUNT(id) FROM purchase_orders 
                    WHERE so_number = %s AND status = 'Approved'
                """, (so_number,))
                approved_pos = cursor.fetchone()[0]

                if total_pos > 0 and total_pos == approved_pos:
                    print(f"All POs for SO {so_number} are approved. Setting SO status to 'PO Complete'.")
                    cursor.execute("""
                        UPDATE commissions SET status = 'PO Complete' 
                        WHERE so_number = %s
                    """, (so_number,))
                    conn.commit()
                else:
                    print(f"SO {so_number} still has pending POs ({approved_pos}/{total_pos} approved).")
                    
        except Exception as e:
            print(f"Error in _check_and_complete_so: {e}")
            if conn: conn.rollback()
        finally:
            if conn: self.app_container.release_connection(conn)