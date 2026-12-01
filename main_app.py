import matplotlib
import tkinter as tk
import popup_placement
from customtkinter import set_appearance_mode, CTk, CTkToplevel, CTkLabel, CTkFont, CTkFrame, CTkImage, CTkProgressBar
import psycopg2
from psycopg2.extras import DictCursor
from psycopg2 import pool
from tkinter import messagebox
from datetime import datetime, timedelta
import threading
import time
import os
import sys
from PIL import Image, ImageTk
import ctypes
from sqlalchemy import create_engine
import pandas as pd
from history_windows import CommissionHistoryWindow 
import matplotlib.font_manager
from psycopg2.pool import ThreadedConnectionPool


import traceback
from hr_windows import EditPOWindowByHR
from sales_proxy_screen import SalesProxyScreen
# +++ START: เพิ่ม Import ที่จำเป็น +++
from so_selection_dialog import SOSelectionDialog
import po_document_generator

# +++ END +++

# We keep this part for type hinting, which helps the code editor but doesn't run
from typing import TYPE_CHECKING
if TYPE_CHECKING:
    from login_screen import LoginScreen
    from commission_app import CommissionApp
    from purchasing_screen import PurchasingScreen
    from hr_screen import HRScreen
    from history_windows import PurchaseHistoryWindow, CommissionHistoryWindow, PurchaseDetailWindow, SalesDataViewerWindow
    from edit_commission_window import EditCommissionWindow
    from purchasing_manager_screen import PurchasingManagerScreen
    from sales_manager_screen import SalesManagerScreen
    from director_screen import DirectorScreen


def setup_matplotlib_font():
    try:
        # ใช้ฟังก์ชัน resource_path ที่มีอยู่แล้วเพื่อหาตำแหน่งฟอนต์
        # ตรวจสอบให้แน่ใจว่าในโฟลเดอร์ resources ของคุณมีไฟล์ THSarabunNew.ttf อยู่
        font_path = resource_path(os.path.join('resources', 'THSarabunNew.ttf'))
        
        # สั่งให้ Matplotlib เพิ่มฟอนต์นี้เข้าไปในระบบ
        matplotlib.font_manager.fontManager.addfont(font_path)
        
        # ตั้งค่าให้กราฟทุกชิ้นใช้ฟอนต์ 'TH Sarabun New' เป็นหลัก
        matplotlib.rc('font', family='TH Sarabun New') 
        print("ตั้งค่าฟอนต์ภาษาไทยสำหรับ Matplotlib เรียบร้อยแล้ว")
    except Exception as e:
        print(f"เกิดข้อผิดพลาดในการตั้งค่าฟอนต์ Matplotlib: {e}")
# ==============================================================================
# <<< END: สิ้นสุดโค้ดที่เพิ่มเข้ามา >>>


def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except AttributeError:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# <<< START: เรียกใช้ฟังก์ชันตั้งค่าฟอนต์ที่เราสร้างไว้ >>>
# เราจะเรียกใช้ฟังก์ชันนี้หลังจากที่ resource_path ถูกสร้างแล้ว
setup_matplotlib_font()
# <<< END >>>

class NotificationPopup(CTkToplevel):
    def __init__(self, master, title, message, details="", duration=7000, height=120):
        super().__init__(master)
        self.lift()
        self.attributes("-topmost", True)
        self.overrideredirect(True)
        main_frame = CTkFrame(self, corner_radius=10, border_width=2, border_color="#3B82F6")
        main_frame.pack(padx=2, pady=2, fill="both", expand=True)
        CTkLabel(main_frame, text=title, font=CTkFont(size=16, weight="bold")).pack(anchor="w", padx=15, pady=(10, 2))
        CTkLabel(main_frame, text=message, font=CTkFont(size=14), wraplength=380, justify="left").pack(anchor="w", padx=15, pady=(0, 10))
        self.after(duration, self._safe_destroy)
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        width = 400
        x = screen_width - width - 20
        y = screen_height - height - 60
        self.geometry(f"{width}x{height}+{x}+{y}")

    def _safe_destroy(self):
        try:
            if self.winfo_exists():
                self.destroy()
        except Exception:
            pass

    def _revert_withdraw_after_windows_set_titlebar_color(self):
        # CTkToplevel schedules this 10ms after init; guard against destroy race condition
        try:
            if self.winfo_exists():
                super()._revert_withdraw_after_windows_set_titlebar_color()
        except Exception:
            pass

APP_VERSION = "2026.06"

class LoadingWindow(CTkToplevel):
    _STAGES = [
        "กำลังตรวจสอบสิทธิ์...",
        "กำลังเชื่อมต่อฐานข้อมูล...",
        "กำลังโหลดข้อมูลผู้ใช้งาน...",
        "กำลังเตรียม Dashboard...",
        "กำลังสร้างหน้าจอ...",
        "เกือบเสร็จแล้ว...",
    ]

    def _revert_withdraw_after_windows_set_titlebar_color(self):
        # CTkToplevel schedules this 10ms after init; guard against destroy race condition
        try:
            if self.winfo_exists():
                super()._revert_withdraw_after_windows_set_titlebar_color()
        except Exception:
            pass

    def __init__(self, master):
        super().__init__(master)
        self.title("Loading")
        self.overrideredirect(True)
        self.resizable(False, False)
        self.configure(fg_color="#DBEAFE")
        master.update_idletasks()
        W = master.winfo_width()
        H = master.winfo_height()
        x = master.winfo_rootx()
        y = master.winfo_rooty()
        self.geometry(f"{W}x{H}+{x}+{y}")

        # Gradient background via canvas
        import tkinter as _tk
        canvas = _tk.Canvas(self, bg="#DBEAFE", highlightthickness=0)
        canvas.place(x=0, y=0, relwidth=1, relheight=1)
        self.bind("<Configure>", lambda e: self._draw_gradient(canvas))
        self._draw_gradient(canvas)

        # Card — white card
        card = CTkFrame(self, fg_color="#FFFFFF", corner_radius=20,
                        border_width=1, border_color="#C8DFF7")
        card.place(relx=0.5, rely=0.5, anchor="center")

        # Inner padding frame
        center = CTkFrame(card, fg_color="transparent")
        center.pack(padx=48, pady=40)

        # Logo with pulse animation
        self._logo_label = None
        self._pil_image = None
        try:
            logo_path = resource_path("company_logo.png")
            self._pil_image = Image.open(logo_path)
            logo_image = CTkImage(light_image=self._pil_image, dark_image=self._pil_image, size=(200, 200))
            self._logo_label = CTkLabel(center, image=logo_image, text="", fg_color="transparent")
            self._logo_label.pack()
        except Exception:
            self._logo_label = CTkLabel(center, text="A+", font=CTkFont(size=60, weight="bold"),
                                        text_color="#F59E0B", fg_color="transparent")
            self._logo_label.pack()

        # App name + subtitle
        CTkLabel(center, text="A+ WATSADU ONLINE",
                 font=CTkFont(size=15, weight="bold", family="Tahoma"),
                 text_color="#1E3A5C", fg_color="transparent").pack(pady=(16, 0))
        CTkLabel(center, text="Sales & Operations Management System",
                 font=CTkFont(size=11, family="Tahoma"),
                 text_color="#4A7AAF", fg_color="transparent").pack(pady=(3, 0))

        # Stage label
        self._stage_idx = 0
        self.label = CTkLabel(center, text=self._STAGES[0],
                              font=CTkFont(size=13, family="Tahoma"),
                              text_color="#4A7AAF", fg_color="transparent")
        self.label.pack(pady=(28, 0))

        # Progress bar
        self.progressbar = CTkProgressBar(center, mode="indeterminate",
                                          width=300, height=5, corner_radius=999,
                                          fg_color="#BFDBFE",
                                          progress_color="#2563EB")
        self.progressbar.pack(pady=(10, 0))

        # Version bottom-right
        CTkLabel(self, text=f"Build {APP_VERSION}",
                 font=CTkFont(size=10, family="Tahoma"),
                 text_color="#93C5FD", fg_color="transparent").place(relx=1.0, rely=1.0,
                                                                      anchor="se", x=-12, y=-10)

        self.progressbar.start()
        self.lift()
        self.grab_set()
        self._cycle_stage()
        self._pulse_step = 0
        self._animate_logo()

    def _draw_gradient(self, canvas):
        try:
            canvas.delete("grad")
            w = self.winfo_width() or 800
            h = self.winfo_height() or 600
            steps = 40
            # #DBEAFE (ฟ้าอ่อน) → #EBF5FF (ขาวฟ้า)
            for i in range(steps):
                r = int(0xDB + (0xEB - 0xDB) * i / steps)
                g = int(0xEA + (0xF5 - 0xEA) * i / steps)
                b = int(0xFE + (0xFF - 0xFE) * i / steps)
                color = f"#{r:02x}{g:02x}{b:02x}"
                y0 = h * i // steps
                y1 = h * (i + 1) // steps
                canvas.create_rectangle(0, y0, w, y1, fill=color, outline="", tags="grad")
        except Exception:
            pass

    def _animate_logo(self):
        if not self.winfo_exists() or self._logo_label is None or self._pil_image is None:
            return
        import math
        self._pulse_step += 1
        scale = 1.0 + 0.025 * math.sin(self._pulse_step * 0.15)
        sz = int(175 * scale)
        try:
            img = CTkImage(light_image=self._pil_image, dark_image=self._pil_image, size=(sz, sz))
            self._logo_label.configure(image=img)
        except Exception:
            pass
        self._anim_job = self.after(40, self._animate_logo)

    def _cycle_stage(self):
        if not self.winfo_exists():
            return
        self._stage_idx = (self._stage_idx + 1) % len(self._STAGES)
        self.label.configure(text=self._STAGES[self._stage_idx])
        self._job = self.after(900, self._cycle_stage)

    def set_stage(self, text: str):
        if self.winfo_exists():
            self.label.configure(text=text)

    def stop_animation(self):
        for job in ("_job", "_anim_job"):
            try:
                self.after_cancel(getattr(self, job))
            except Exception:
                pass
        self.progressbar.stop()
        if self.winfo_exists():
            self.label.configure(text="✓  พร้อมใช้งาน", text_color="#34D399")

class AppContainer(CTk):
    def __init__(self):
        # แก้ lag เวลาย้ายหน้าต่างระหว่างจอ — ป้องกัน Windows trigger DPI rescale ทุก widget
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            pass
        import customtkinter as _ctk
        _ctk.deactivate_automatic_dpi_awareness()

        super().__init__()
        self.hr_screen = None

        # freeze repaint ระหว่างลากหน้าต่าง → redraw ครั้งเดียวตอนหยุด
        self._drag_job = None
        self._drag_hwnd = None
        self.bind("<Configure>", self._on_window_configure)
        try:
            icon_image = Image.open(resource_path("app_icon.ico"))
            icon_photo = ImageTk.PhotoImage(icon_image)
            self.iconphoto(True, icon_photo)
        except Exception as e:
            print(f"Failed to set iconphoto: {e}")

        myappid = 'mycompany.myapplication.subproduct.version'
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)

        self.title("A+ Smart Solution")
        try:
            self.iconbitmap(resource_path("app_icon.ico"))
        except tk.TclError:
            print("ไม่พบไฟล์ไอคอน app_icon.ico หรือไฟล์ไม่ใช่รูปแบบที่ถูกต้อง")
        self.geometry("1600x900")
        set_appearance_mode("Light")
        popup_placement.install(self)          # popup เด้งจอเดียวกับหน้าต่างหลักเสมอ
        # ค้นหาบรรทัดนี้ใน __init__
        self.THEME = {
            "sale": {"primary": "#3B82F6", "header": "#1D4ED8", "bg": "#EFF6FF", "row": "#EFF6FF"}, 
            "hr": {"primary": "#16A34A", "header": "#15803D", "bg": "#F0FDF4"}, 
            "purchasing": {"primary": "#7C3AED", "header": "#6D28D9", "bg": "#F5F3FF", "row": "#F5F3FF"},
            # +++ [เพิ่มใหม่] ธีมสำหรับ Transport Admin (สีส้ม) +++
            "transport": {"primary": "#F59E0B", "header": "#B45309", "bg": "#FFFBEB"} 
        }
        self.db_pool = None
        self.HEADER_MAP = { 
                'id': 'ID', 'timestamp': 'เวลาบันทึก', 'status': 'สถานะ', 'is_active': 'Active', 'original_id': 'Original ID', 'so_number': 'เลขที่ SO', 'bill_date': 'วันที่บิล', 'customer_id': 'รหัสลูกค้า', 'customer_name': 'ชื่อลูกค้า', 'customer_type': 'ประเภทลูกค้า', 'credit_term': 'เครดิต', 'sales_service_amount': 'ยอดขาย/บริการ','payment_date': 'วันที่ชำระหลัก', 'total_payment_amount': 'ยอดชำระรวม', 'payment_before_vat': 'ยอดชำระก่อน VAT','payment_no_vat': 'ยอดชำระไม่มี VAT', 'difference_amount': 'ผลต่าง', 'vat_deduction': 'หัก ณ ที่จ่าย (VAT)','no_vat_deduction': 'หัก ณ ที่จ่าย (ไม่มี VAT)', 'shipping_cost': 'ค่าขนส่ง', 'delivery_date': 'วันที่จัดส่ง','separate_shipping_charge': 'ค่ารถเก็บเงินแยก', 'brokerage_fee': 'ค่านายหน้า', 'giveaways': 'ของแถม','coupons': 'คูปอง', 'transfer_fee': 'ค่าธรรมเนียมโอน', 'credit_card_fee': 'ค่าธรรมเนียมบัตร','wht_3_percent': 'ภาษีหัก ณ ที่จ่าย 3%', 'commission_month': 'เดือนคอมมิชชั่น', 'commission_year': 'ปีคอมมิชชั่น','final_commission': 'คอมมิชชั่นสุดท้าย', 'product_vat_7': 'VAT สินค้า 7%', 'shipping_vat_7': 'VAT ขนส่ง 7%', 'sales_uploaded': 'ยอดขาย (Express)', 'margin_db': 'Margin (ระบบ) %', 'margin_uploaded': 'Margin (Express) %', 'cogs_db': 'ต้นทุน (PU)','cost_db': 'ต้นทุน (PU)', 'cost_uploaded': 'ต้นทุน (Express)','cutting_drilling_fee': 'ค่าบริการตัด/เจาะ','cutting_drilling_fee_vat_option': 'ประเภท VAT ตัด/เจาะ', 'other_service_fee': 'ค่าบริการอื่นๆ','other_service_fee_vat_option': 'ประเภท VAT อื่นๆ', 'sales_service_vat_option': 'ประเภท VAT ยอดขาย','shipping_vat_option': 'ประเภท VAT ค่าส่ง', 'credit_card_fee_vat_option': 'ประเภท VAT บัตร','cash_product_input': 'ยอดสินค้าเงินสด', 'cash_service_total': 'ยอดบริการเงินสด','cash_required_total': 'ยอดต้องชำระเงินสด', 'cash_actual_payment': 'ยอดชำระเงินสดจริง','payment1_date': 'วันที่ชำระ1', 'payment1_method': 'วิธีชำระ1', 'payment2_date': 'วันที่ชำระ2','payment2_method': 'วิธีชำระ2', 'delivery_type': 'ประเภทการจัดส่ง', 'pickup_location': 'สถานที่รับ','relocation_cost': 'ค่าย้าย', 'date_to_warehouse': 'วันที่เข้าคลัง', 'date_to_customer': 'วันที่ส่งลูกค้า','pickup_registration': 'ทะเบียนเข้ารับ', 'department': 'แผนก', 'pur_order': 'PUR Order', 'supplier_name': 'ชื่อซัพพลายเออร์', 'po_number': 'เลขที่ PO', 'rr_number': 'เลขที่ RR', 'po_date': 'วันที่สร้าง PO','po_total_payable': 'ยอดชำระ PO', 'po_creator_key': 'ผู้สร้าง PO', 'sale_name': 'พนักงานขาย','commission_plan': 'แผนค่าคอมฯ', 'sales_target': 'ยอดเป้าหมาย', 'status_db': 'สถานะ (DB)','status_file': 'สถานะ (ไฟล์)', 'user_key': 'รหัสผู้ใช้',
                'rejection_reason': 'เหตุผลที่ปฏิเสธ',
                'last_modified_by': 'แก้ไขล่าสุดโดย',
                'total_cost': 'ต้นทุนรวม (ไม่รวม VAT)',
                'total_weight': 'น้ำหนักรวม (กก.)',
                'wht_3_percent_checked': 'หัก ณ ที่จ่าย 3% (Y/N)',
                'wht_3_percent_amount': 'ยอดหัก ณ ที่จ่าย 3%',
                'vat_7_percent_checked': 'VAT 7% (Y/N)',
                'vat_7_percent_amount': 'ยอด VAT 7%',
                'grand_total': 'ยอดรวมสุทธิที่ต้องชำระ',
                'approval_status': 'สถานะการอนุมัติ',
                'po_mode': 'โหมด PO',
                'approver_manager1_key': 'ผู้อนุมัติ 1',
                'approval_date_manager1': 'วันที่อนุมัติ 1',
                'approver_manager2_key': 'ผู้อนุมัติ 2',
                'approval_date_manager2': 'วันที่อนุมัติ 2',
                'approver_hr_key': 'ผู้อนุมัติ (HR)',
                'approval_date_hr': 'วันที่อนุมัติ (HR)',
                'shipping_to_stock_vat_type': 'ประเภท VAT (ส่งเข้าสต็อก)',
                'shipping_to_site_vat_type': 'ประเภท VAT (ส่งเข้าไซต์)',
                'shipping_to_stock_shipper': 'ผู้จัดส่ง (เข้าสต็อก)',
                'shipping_to_site_shipper': 'ผู้จัดส่ง (เข้าไซต์)',
                'shipping_to_stock_date': 'วันที่ส่ง (เข้าสต็อก)',
                'shipping_to_stock_notes': 'หมายเหตุ (เข้าสต็อก)',
                'shipping_to_site_date': 'วันที่ส่ง (เข้าไซต์)',
                'shipping_to_site_notes': 'หมายเหตุ (เข้าไซต์)',
                'approver_manager3_key': 'ผู้อนุมัติ 3',
                'approval_date_manager3': 'วันที่อนุมัติ 3',
                'approver_director_key': 'ผู้อนุมัติ (ผู้บริหาร)',
                'approval_date_director': 'วันที่อนุมัติ (ผู้บริหาร)',
                'shipping_to_stock_cost': 'ค่าขนส่ง (ส่งเข้าสต็อก)',
                'shipping_to_site_cost': 'ค่าขนส่ง (ส่งเข้าไซต์)',
                # เพิ่มคอลัมน์ใหม่จากภาพล่าสุดที่คุณส่งมา
                'hired_truck_cost': 'ค่ารถขนส่ง',
                'shipping_company_name': 'บริษัทขนส่ง',
                'truck_name': 'ชื่อรถ',
                'actual_payment_amount': 'ยอดชำระจริง',
                'actual_payment_date': 'วันที่ชำระจริง',
                'supplier_account_number': 'เลขที่บัญชีซัพพลายเออร์',
                'shipping_type': 'ประเภทการขนส่ง',
                'shipping_notes': 'หมายเหตุการขนส่ง' ,
                'final_sales_amount': 'ยอดขายสุดท้าย',
                'final_cost_amount': 'ต้นทุนสุดท้าย',
                'final_gp': 'กำไรขั้นต้น (GP)',
                'final_margin': 'Margin สุดท้าย (%)',
                'final_commission': 'คอมมิชชั่นสุดท้าย',
            }
        self.pg_engine = None
        self.current_user_key = None
        
        self._resize_timer = None
        self.bind("<Configure>", self._on_window_resize_or_move)
        self.notification_poll_id = None
        try:
            db_params = {"host": "Server-APrime", "dbname": "aplus_com_test", "user": "app_user", "password": "cailfornia123"}
            self.db_pool = psycopg2.pool.SimpleConnectionPool(1, 10, **db_params)
            # pool_pre_ping=True: เช็ค connection ก่อนใช้ทุกครั้ง ถ้า server ปิด connection ทิ้งไปแล้ว
            # (เช่น idle timeout ของ network/firewall) จะ reconnect ให้อัตโนมัติ แทนที่จะโยน
            # "server closed the connection unexpectedly" ให้ user เจอตรงๆ แบบที่เคยเกิดขึ้น
            # pool_recycle=280: รีไซเคิล connection ที่แช่ไว้นานเกิน ~4.6 นาที กันโดน idle-timeout ตัดก่อน
            self.pg_engine = create_engine(
                f'postgresql+psycopg2://{db_params["user"]}:{db_params["password"]}@{db_params["host"]}:5432/{db_params["dbname"]}?client_encoding=utf8',
                pool_pre_ping=True, pool_recycle=280)
            conn = self.get_connection()
            print("Database connection pool created successfully.")
            self.release_connection(conn)
            
            self.stop_background_threads = threading.Event()
            
            submission_thread = threading.Thread(target=self._run_background_task, args=(self._auto_submit_commissions, 3600), daemon=True)
            submission_thread.start()

            po_submission_thread = threading.Thread(target=self._run_background_task, args=(self._auto_submit_overdue_pos, 3600), daemon=True)
            po_submission_thread.start()

        except psycopg2.OperationalError as e:
            messagebox.showerror("Connection Error", f"ไม่สามารถเชื่อมต่อฐานข้อมูล PostgreSQL ได้:\n{e}")
            self.after(100, self.destroy)
            return
        except Exception as e:
            messagebox.showerror("Database Setup Error", f"เกิดข้อผิดพลาดในการตั้งค่าฐานข้อมูล:\n{e}")
            self.after(100, self.destroy)
            return
        self._create_initial_db_tables()
        self.show_login_screen()
    
    def _on_window_resize_or_move(self, event):
        # ถ้าหน้าต่างถูกซ่อนหรือถูกทำลายไปแล้ว ไม่ต้องทำอะไร
        try:
            if not self.winfo_exists() or not self.winfo_viewable():
                return
        except Exception:
            return

        # ยกเลิก Timer เก่า
        if self._resize_timer:
            try:
                self.after_cancel(self._resize_timer)
            except Exception:
                pass
        
        # ตั้ง Timer ใหม่
        try:
            self._resize_timer = self.after(250, self._safe_update_idletasks)
        except Exception:
            pass

    def _safe_update_idletasks(self):
        """ฟังก์ชันช่วยสำหรับอัปเดตหน้าจอที่ปลอดภัยต่อการปิดโปรแกรม"""
        self._resize_timer = None 
        try:
            # เช็คว่าหน้าต่างยังอยู่และยังแสดงผลอยู่ไหม
            if self.winfo_exists() and self.winfo_viewable():
                self.update_idletasks()
        except Exception:
            pass

    def show_po_edit_window_for_hr(self, po_id, refresh_callback):
        """เปิดหน้าต่างสำหรับให้ HR แก้ไขข้อมูล PO โดยเฉพาะ"""
        try:
            edit_window = EditPOWindowByHR(
                master=self,
                app_container=self,
                po_id=po_id,
                on_close_callback=refresh_callback
            )
        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"ไม่สามารถเปิดหน้าต่างแก้ไข PO ได้: {e}")
            traceback.print_exc()
    
    def _run_background_task(self, task_function, interval_seconds):
        while not self.stop_background_threads.is_set():
            try:
                task_function()
            except Exception as e:
                print(f"Error in background task {task_function.__name__}: {e}")
            self.stop_background_threads.wait(interval_seconds)
    
    def _auto_submit_overdue_pos(self):
        print("Running auto-submit check for overdue POs...")
        conn = None
        try:
            conn = self.get_connection()
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                twenty_four_hours_ago = datetime.now() - timedelta(hours=24)
                
                # --- START: แก้ไข Query ตรงนี้ ---
                # เปลี่ยนจากการใช้ claim_timestamp มาเป็น timestamp ของ po โดยตรง
                # และ JOIN ตาราง commissions เพื่อหา user_key ที่เป็นคน Claim
                cursor.execute("""
                    SELECT po.id, po.so_number, po.po_number 
                    FROM purchase_orders po
                    JOIN commissions c ON po.so_number = c.so_number
                    WHERE po.status = 'Draft' AND c.status = 'PO In Progress' 
                    AND c.claim_timestamp < %s
                """, (twenty_four_hours_ago,))
                overdue_pos = cursor.fetchall()

                if not overdue_pos:
                    print("No overdue POs found.")
                    return

                overdue_po_ids = [po['id'] for po in overdue_pos]
                print(f"Found overdue POs: {overdue_po_ids}. Submitting...")

                # --- START: แก้ไข Logic การ Update ---
                # แปลง List ของ ID ให้เป็น Tuple สำหรับใช้กับ IN clause
                ids_tuple = tuple(overdue_po_ids)
                
                # ใช้ IN clause ที่ถูกต้อง (ไม่ใช้ execute_values สำหรับ UPDATE)
                # ตรวจสอบให้แน่ใจว่า ids_tuple ไม่ใช่ Tuple ว่าง
                if ids_tuple:
                    update_query = "UPDATE purchase_orders SET status = 'Pending Approval', approval_status = 'Pending Mgr 1' WHERE id IN %s"
                    cursor.execute(update_query, (ids_tuple,))
                # --- END: สิ้นสุดการแก้ไข ---

                    # อัปเดตสถานะ commissions ที่เกี่ยวข้อง (ถ้าต้องการ)
                    affected_so_numbers = tuple(set(po['so_number'] for po in overdue_pos))
                    if affected_so_numbers:
                        cursor.execute("UPDATE commissions SET status = 'PO Sent' WHERE so_number IN %s "
                                       "AND is_active = 1 AND status = 'PO In Progress'", (affected_so_numbers,))

                    # สร้าง Notification (เหมือนเดิม)
                    cursor.execute("SELECT sale_key FROM sales_users WHERE role = 'Purchasing Manager' AND status = 'Active'")
                    manager_keys = [row['sale_key'] for row in cursor.fetchall()]
                    
                    notif_data = []
                    for po in overdue_pos:
                        message = f"AUTO-SUBMIT: PO ({po['po_number']}) ถูกส่งอัตโนมัติเนื่องจากเกินกำหนด 24 ชม."
                        for manager_key in manager_keys:
                            notif_data.append((manager_key, message, False, po['id']))
                    
                    if notif_data:
                        psycopg2.extras.execute_values(cursor, "INSERT INTO notifications (user_key_to_notify, message, is_read, related_po_id) VALUES %s", notif_data)
                    
                    conn.commit()
                    print(f"Successfully auto-submitted {len(overdue_po_ids)} POs.")

        except Exception as e:
            print(f"Error during auto-submission of overdue POs: {e}")
            if conn: conn.rollback()
        finally:
            self.release_connection(conn)


    def _check_for_notifications(self):
        # --- [1] จุดตรวจสอบที่ 1: เช็คว่าหน้าต่างหลักยังอยู่หรือไม่ ---
        # ถ้าหน้าต่างถูกปิดไปแล้ว (destroy) ให้หยุดทำงานทันที เพื่อป้องกัน Error
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return
        # --------------------------------------------------------

        if not self.current_user_key: 
            # ถ้ายังไม่มี user key (ยังไม่ login) ให้รอรอบถัดไป
            # ต้องตั้งเวลาทำงานรอบถัดไปก่อน return ไม่งั้น loop จะหยุด
            try:
                if self.winfo_exists():
                    self.notification_poll_id = self.after(15000, self._check_for_notifications)
            except Exception:
                pass
            return
        
        conn = None
        try:
            conn = self.get_connection()
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cursor:
                # ข้อความค้างอ่านสะสมได้เป็นร้อย/พัน (เช่น กรรมการไม่ได้เปิดโปรแกรมนาน) — ห้ามเด้ง popup ทีละข้อความ
                # (เดิม 567 ข้อความ = 567 หน้าต่างพร้อมกัน เครื่องค้าง) → ≤3 ข้อความเด้งทีละใบเว้นจังหวะ, เกินนั้นเด้งใบเดียวสรุป
                # แล้วมาร์คอ่านทั้งหมดในคำสั่งเดียว; [DEFER]/[HR_CANCEL] ยังคงให้หน้าจอของมันจัดการเอง
                _not_special = "AND message NOT LIKE '[DEFER]%%' AND message NOT LIKE '[HR_CANCEL]%%'"
                cursor.execute(
                    "SELECT id, message FROM notifications WHERE user_key_to_notify = %s AND is_read = FALSE "
                    + _not_special + " ORDER BY id DESC LIMIT 4", (self.current_user_key,))
                latest = cursor.fetchall()

                if latest:
                    if len(latest) <= 3:
                        shown = list(reversed(latest))          # เก่า → ใหม่
                        for k, notif in enumerate(shown):
                            def _pop(msg=notif['message']):
                                try:
                                    if self.winfo_exists():
                                        NotificationPopup(self, title="📬 ท่านมีข้อความใหม่", message=msg)
                                except Exception:
                                    pass
                            self.after(k * 1500, _pop)
                        cursor.execute("UPDATE notifications SET is_read = TRUE WHERE id = ANY(%s)",
                                       ([n['id'] for n in shown],))
                    else:
                        cursor.execute(
                            "SELECT COUNT(*) FROM notifications WHERE user_key_to_notify = %s AND is_read = FALSE "
                            + _not_special, (self.current_user_key,))
                        total_unread = cursor.fetchone()[0]
                        lines = []
                        for n in latest[:3]:                    # ใหม่สุด 3 ข้อความ
                            msg = " ".join(str(n['message']).split())
                            lines.append("• " + (msg if len(msg) <= 60 else msg[:57] + "..."))
                        lines.append(f"…และอีก {total_unread - 3:,} รายการ")
                        try:
                            if self.winfo_exists():
                                NotificationPopup(self, title=f"📬 ท่านมีข้อความใหม่ {total_unread:,} รายการ",
                                                  message="\n".join(lines), duration=10000, height=190)
                        except Exception:
                            pass
                        cursor.execute(
                            "UPDATE notifications SET is_read = TRUE WHERE user_key_to_notify = %s AND is_read = FALSE "
                            + _not_special, (self.current_user_key,))

                if latest:
                    conn.commit()
                    
                    # --- [3] จุดตรวจสอบที่ 3: ก่อนอัปเดตหน้าจออื่น ---
                    # เช็คว่าหน้าจอปัจจุบัน (เช่น PurchasingScreen) ยังเปิดอยู่ไหม
                    if hasattr(self, 'current_screen') and self.current_screen is not None:
                        try:
                            if self.current_screen.winfo_exists() and hasattr(self.current_screen, '_update_tasks_badge'):
                                self.current_screen._update_tasks_badge()
                        except Exception:
                            pass # ข้ามไปถ้าหน้าจอถูกปิดแล้ว

        except Exception as e:
            # ดักจับ Error ตอนปิดโปรแกรม ไม่ให้รก Terminal
            ignored = ("application has been destroyed", "bad window path name",
                       "connection already closed", "connection pool is closed")
            if not any(s in str(e) for s in ignored):
                print(f"Error checking for notifications: {e}")
            try:
                if conn: conn.rollback()
            except Exception:
                pass
        finally:
            try:
                if conn: self.release_connection(conn)
            except Exception:
                pass
        
        # --- [4] จุดตรวจสอบที่ 4: ตั้งเวลาทำงานรอบถัดไป ---
        # สำคัญ: ต้องเก็บ ID ไว้ใน self.notification_poll_id เพื่อให้ on_closing สั่งยกเลิกได้
        try:
            if self.winfo_exists():
                self.notification_poll_id = self.after(15000, self._check_for_notifications)
        except Exception:
            pass

    def get_connection(self):
        """ดึง connection จาก pool — เช็คก่อนว่ายังใช้ได้จริงไหม (pre-ping) เพราะ psycopg2's
        SimpleConnectionPool ไม่เช็คให้เอง ถ้า server/firewall ปิด connection ทิ้งไปแล้วตอน idle
        (เช่น error 'server closed the connection unexpectedly' ที่ user เจอตอนกด 'นำส่งข้อมูล')
        connection เก่าที่แช่ไว้ใน pool จะยังดูเหมือนใช้ได้จนกว่าจะลอง query จริงแล้วพัง — เช็คแล้วขอใหม่
        แทนถ้าเจอว่าเสีย ดีกว่าปล่อยให้ user เจอ error ตรงๆ"""
        if not self.db_pool:
            return None
        conn = self.db_pool.getconn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT 1")
            conn.rollback()  # ปิด transaction ที่เปิดจาก SELECT 1 เอง ไม่ให้ค้างติดไปกับ connection ที่คืนออกไป
        except Exception:
            try:
                self.db_pool.putconn(conn, close=True)
            except Exception:
                pass
            conn = self.db_pool.getconn()
        return conn

    def release_connection(self, conn):
        if self.db_pool and conn: self.db_pool.putconn(conn)

    def _auto_submit_commissions(self):
        now = datetime.now()
        conn = None
        try:
            conn = self.get_connection()
            with conn.cursor() as cursor:
                # --- Logic สำหรับ Inbound/Other Sales (ตัดรอบวันที่ 27) ---
                try:
                    inbound_deadline = now.replace(day=27, hour=17, minute=30, second=0, microsecond=0)
                    if now > inbound_deadline:
                        current_month = now.month
                        current_year = now.year
                        
                        # ✅ แก้ไข: เปลี่ยนสถานะปลายทางเป็น 'Pending Sale Manager Approval'
                        # ✅ แก้ไข: เพิ่ม 'Draft' เข้าไปในเงื่อนไขต้นทาง
                        sql_inbound = """
                            UPDATE commissions c SET status = 'Pending Sale Manager Approval' 
                            FROM sales_users su 
                            WHERE c.sale_key = su.sale_key 
                            AND c.status IN ('Draft', 'Original') 
                            AND (su.sale_type IS NULL OR su.sale_type != 'Outbound')
                            AND c.commission_month = %s
                            AND c.commission_year = %s
                            AND c.support_user_key IS NULL;
                        """
                        cursor.execute(sql_inbound, (current_month, current_year))

                        if cursor.rowcount > 0:
                            conn.commit()
                            print(f"Auto-submitted {cursor.rowcount} Inbound records to Pending Sale Manager.")
                except ValueError: pass

                # --- Logic สำหรับ Outbound Sales (ตัดรอบวันที่ 3 ของเดือนถัดไป) ---
                outbound_deadline = now.replace(day=3, hour=17, minute=30, second=0, microsecond=0)
                if now > outbound_deadline:
                    last_month_date = now - timedelta(days=5) 
                    target_month = last_month_date.month
                    target_year = last_month_date.year
                    
                    # ✅ แก้ไข: เปลี่ยนสถานะปลายทางเป็น 'Pending Sale Manager Approval'
                    sql_outbound = """
                        UPDATE commissions c SET status = 'Pending Sale Manager Approval' 
                            FROM sales_users su 
                            WHERE c.sale_key = su.sale_key 
                            AND c.status IN ('Draft', 'Original') 
                            AND su.sale_type = 'Outbound' 
                            AND c.commission_month = %s 
                            AND c.commission_year = %s
                            AND c.support_user_key IS NULL;
                    """
                    cursor.execute(sql_outbound, (target_month, target_year))
                    
                    if cursor.rowcount > 0:
                        conn.commit()
                        print(f"Auto-submitted {cursor.rowcount} Outbound records to Pending Sale Manager.")

        except Exception as e:
            print(f"Error during auto-submission: {e}")
            if conn: conn.rollback()
        finally:
            self.release_connection(conn)

    def _create_initial_db_tables(self):
        conn = None
        try:
            conn = self.get_connection()
            with conn.cursor() as cursor:
                # 1. ตาราง Sales Users (คงเดิม)
                cursor.execute("CREATE TABLE IF NOT EXISTS sales_users (id SERIAL PRIMARY KEY, sale_key TEXT UNIQUE NOT NULL, sale_name TEXT NOT NULL, password_hash TEXT, role TEXT DEFAULT 'Sale', sales_target REAL DEFAULT 0, status TEXT DEFAULT 'Active', sale_type TEXT)")
                
                # 2. ตาราง Customers (คงเดิม)
                cursor.execute("CREATE TABLE IF NOT EXISTS customers (id SERIAL PRIMARY KEY, customer_code TEXT UNIQUE NOT NULL, customer_name TEXT NOT NULL, credit_term TEXT)")
                
                # 3. ตาราง Commissions (SO)
                # ✅ แก้ไข: เพิ่ม approver_sale_manager_key และ approval_date_sale_manager เข้าไปท้ายสุด
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS commissions (
                        id SERIAL PRIMARY KEY, bill_date TEXT, customer_id TEXT, customer_name TEXT, 
                        so_number TEXT, sales_service_amount REAL, payment_date TEXT, shipping_cost REAL, 
                        delivery_date TEXT, total_payment_amount REAL, vat_deduction REAL, 
                        no_vat_deduction REAL, brokerage_fee REAL, giveaways REAL, coupons REAL, 
                        transfer_fee REAL, credit_card_fee REAL, wht_3_percent REAL, product_vat_7 REAL, 
                        shipping_vat_7 REAL, difference_amount REAL, sale_key TEXT, timestamp TEXT, 
                        status TEXT, is_active INTEGER, original_id INTEGER, payment_before_vat REAL DEFAULT 0, 
                        payment_no_vat REAL DEFAULT 0, separate_shipping_charge REAL DEFAULT 0, 
                        customer_type TEXT, credit_term TEXT, commission_month INTEGER, 
                        commission_year INTEGER, rejection_reason TEXT, claim_timestamp TIMESTAMP,
                        approver_sale_manager_key TEXT, approval_date_sale_manager TIMESTAMP
                    )
                """)
                
                # 4. ตาราง SO Edit Requests (คำขอแก้ไขรอบเดือนค่าคอมจาก Sale)
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS so_edit_requests (
                        id SERIAL PRIMARY KEY,
                        commission_id INTEGER NOT NULL,
                        so_number TEXT,
                        sale_key TEXT,
                        sale_name TEXT,
                        requested_commission_month INTEGER,
                        requested_commission_year INTEGER,
                        current_commission_month INTEGER,
                        current_commission_year INTEGER,
                        request_reason TEXT,
                        status TEXT DEFAULT 'pending',
                        requested_at TIMESTAMP DEFAULT NOW(),
                        reviewed_by TEXT,
                        reviewed_at TIMESTAMP,
                        review_note TEXT
                    )
                """)

                # ... (ตารางอื่นๆ คงเดิมของคุณ) ...
            conn.commit()
        except Exception as e:
            messagebox.showerror("Database Setup Error", f"ไม่สามารถสร้างตารางเริ่มต้นได้: {e}")
            if conn: conn.rollback()
        finally:
            self.release_connection(conn)

    def show_screen(self, screen_class, **kwargs):
        for widget in self.winfo_children():
            widget.destroy()
        loading_win = LoadingWindow(self)
        self.update_idletasks()
        self.current_user_key = kwargs.get('user_key') or kwargs.get('sale_key')
        self.current_user_role = kwargs.get('user_role')
        if self.notification_poll_id:
           self.after_cancel(self.notification_poll_id)
        self.after(5000, self._check_for_notifications)
        def create_new_screen_and_close_loading():
            from hr_screen import HRScreen
            loading_win.set_stage("กำลังสร้างหน้าจอ...")
            screen = screen_class(self, **kwargs)
            screen.pack(fill="both", expand=True)
            if isinstance(screen, HRScreen):
                self.hr_screen = screen
            else:
                self.hr_screen = None
            loading_win.set_stage("เกือบเสร็จแล้ว...")
            self.update_idletasks()
            loading_win.stop_animation()
            self.after(400, loading_win.destroy)
        self.after(200, create_new_screen_and_close_loading)

    def show_login_screen(self): 
        from login_screen import LoginScreen
        self.show_screen(LoginScreen, app_container=self)

    def show_main_app(self, sale_key, sale_name, user_role): 
        from commission_app import CommissionApp
        # ✅ แก้ไข: ตรวจสอบว่ามีการส่ง user_role เข้าไปใน parameter ของ CommissionApp
        self.show_screen(
            CommissionApp, 
            sale_key=sale_key, 
            sale_name=sale_name, 
            user_role=user_role, # สำคัญมากสำหรับเช็คเงื่อนไข if self.user_role == 'Sale'
            app_container=self, 
            show_logout_button=True
        )

    def show_hr_screen(self, user_key, user_name, user_role):
        from hr_screen import HRScreen
        self.show_screen(HRScreen, app_container=self, user_key=user_key, user_name=user_name, user_role=user_role)

    def show_purchasing_screen(self, user_key, user_name, user_role):
        from purchasing_screen import PurchasingScreen
        # +++ แก้ไขโดยการเพิ่ม app_container=self เข้าไป +++
        self.show_screen(PurchasingScreen, app_container=self, user_key=user_key, user_name=user_name, user_role=user_role)

    def show_purchasing_manager_screen(self, user_key, user_name, user_role):
        from purchasing_manager_screen import PurchasingManagerScreen
        self.show_screen(PurchasingManagerScreen, app_container=self, user_key=user_key, user_name=user_name, user_role=user_role)

    def show_director_screen(self, user_key, user_name, user_role):
        from director_screen import DirectorScreen
        self.show_screen(DirectorScreen, app_container=self, user_key=user_key, user_name=user_name, user_role=user_role)

    def show_sales_manager_screen(self, user_key, user_name, user_role):
        from sales_manager_screen import SalesManagerScreen
        self.show_screen(SalesManagerScreen, app_container=self, user_key=user_key, user_name=user_name, user_role=user_role)

    def show_history_window(self, sale_key_filter=None, edit_callback=None, support_user_key_filter=None):
        from history_windows import CommissionHistoryWindow

        # สร้างและเปิดหน้าต่างประวัติ SO (CommissionHistoryWindow) เสมอ
        # โดยส่งค่า filter ทั้งหมดที่มีเข้าไป
        win = CommissionHistoryWindow(
            master=self,   # แก้ไข master ให้เป็น self.root เพื่อความเสถียร
            app_container=self,
            sale_key_filter=sale_key_filter,
            on_row_double_click=edit_callback,
            support_user_key_filter=support_user_key_filter
        )
        return win


    def show_purchase_detail_window(self, purchase_id, approve_callback=None, reject_callback=None, on_save_callback=None):
        """
        แสดงหน้าต่างรายละเอียด PO ซึ่งสามารถแก้ไขได้และรับ callback สำหรับการบันทึก
        """
        from history_windows import PurchaseDetailWindow
        PurchaseDetailWindow(
            master=self, 
            app_container=self, 
            purchase_id=purchase_id,
            approve_callback=approve_callback,
            reject_callback=reject_callback,
            on_save_callback=on_save_callback  # <-- เพิ่มการส่งต่อ callback ที่ขาดไป
        )

    def show_edit_commission_window(self, data, refresh_callback, user_role=None):
        from edit_commission_window import EditCommissionWindow
        EditCommissionWindow(parent=self, app_container=self, data=data, refresh_callback=refresh_callback, user_role=user_role)

    def show_hr_verification_window(self, system_data, excel_data, po_data, refresh_callback=None,
                                    target_commission_month=None, target_commission_year=None,
                                    user_role=None):
        from hr_windows import HRVerificationWindow
        win = HRVerificationWindow(
            master=self,
            app_container=self,
            system_data=system_data,
            excel_data=excel_data,
            po_data=po_data,
            refresh_callback=refresh_callback,
            target_commission_month=target_commission_month,
            target_commission_year=target_commission_year,
            user_role=user_role,
        )

    def show_sales_data_viewer(self, so_number):
        from hr_windows import SalesDataViewerWindow
        SalesDataViewerWindow(master=self, app_container=self, so_number=so_number)
    
    # --- START: เพิ่มฟังก์ชันใหม่ 2 ฟังก์ชันนี้เข้ามาในคลาส ---
    def open_so_print_dialog(self):
        """เปิดหน้าต่างสำหรับเลือก SO เพื่อพิมพ์"""
        dialog = SOSelectionDialog(
            master=self,
            pg_engine=self.pg_engine,
            print_callback=self.generate_multi_po_document_for_so
        )

    def generate_multi_po_document_for_so(self, so_number):
        """รวบรวมข้อมูลและสั่งสร้าง PDF สำหรับทุก PO ใน SO ที่เลือก"""
        try:
            # 1. ดึงข้อมูล SO Header (สำหรับคอลัมน์ซ้ายของ PDF)
            so_header_df = pd.read_sql(
                "SELECT * FROM commissions WHERE so_number = %s AND is_active = 1 LIMIT 1",
                self.pg_engine, params=(so_number,)
            )
            if so_header_df.empty:
                messagebox.showerror("ผิดพลาด", f"ไม่พบข้อมูล SO Header สำหรับ {so_number}")
                return
            so_header_data = so_header_df.iloc[0].to_dict()

            # 2. ดึง ID ของ PO ทั้งหมดที่อนุมัติแล้วใน SO นี้
            po_ids_df = pd.read_sql(
                "SELECT id FROM purchase_orders WHERE so_number = %s AND status = 'Approved' ORDER BY id",
                self.pg_engine, params=(so_number,)
            )
            if po_ids_df.empty:
                messagebox.showinfo("ไม่พบข้อมูล", f"ไม่พบใบสั่งซื้อ (PO) ที่อนุมัติแล้วสำหรับ SO: {so_number}")
                return
            
            # 3. วนลูปเพื่อดึงข้อมูลของแต่ละ PO (สำหรับคอลัมน์ขวาของ PDF)
            all_po_data_for_pdf = []
            for po_id in po_ids_df['id']:
                po_header_df = pd.read_sql("SELECT * FROM purchase_orders WHERE id = %s", self.pg_engine, params=(int(po_id),))
                po_items_df = pd.read_sql("SELECT * FROM purchase_order_items WHERE purchase_order_id = %s", self.pg_engine, params=(int(po_id),))
                
                all_po_data_for_pdf.append({
                    'header': po_header_df.iloc[0].to_dict(),
                    'items': po_items_df.to_dict('records')
                })
            
            # 4. เรียกใช้ฟังก์ชันสร้าง PDF เวอร์ชันใหม่
            po_document_generator.generate_multi_po_pdf(so_header_data, all_po_data_for_pdf)

        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"เกิดข้อผิดพลาดระหว่างเตรียมข้อมูล: {e}")
            traceback.print_exc()
    # --- END: สิ้นสุดฟังก์ชันที่เพิ่มเข้ามา ---

    def generate_single_po_document(self, po_id):
        """
        ฟังก์ชันตัวกลางสำหรับพิมพ์ PO ใบเดียวโดยใช้ระบบสร้าง PDF ตัวใหม่
        """
        try:
            # 1. ค้นหา SO Number จาก PO ID ที่ได้รับมา
            so_number_df = pd.read_sql("SELECT so_number FROM purchase_orders WHERE id = %s", self.pg_engine, params=(int(po_id),))
            if so_number_df.empty:
                messagebox.showerror("ผิดพลาด", f"ไม่พบ SO Number สำหรับ PO ID {po_id}")
                return
            so_number = so_number_df.iloc[0]['so_number']

            # 2. ดึงข้อมูล SO Header
            so_header_df = pd.read_sql("SELECT * FROM commissions WHERE so_number = %s AND is_active = 1 LIMIT 1", self.pg_engine, params=(so_number,))
            if so_header_df.empty:
                messagebox.showerror("ผิดพลาด", f"ไม่พบข้อมูล SO Header สำหรับ {so_number}")
                return
            so_header_data = so_header_df.iloc[0].to_dict()

            # 3. ดึงข้อมูลของ PO ใบนี้โดยเฉพาะ
            po_header_df = pd.read_sql("SELECT * FROM purchase_orders WHERE id = %s", self.pg_engine, params=(int(po_id),))
            po_items_df = pd.read_sql("SELECT * FROM purchase_order_items WHERE purchase_order_id = %s", self.pg_engine, params=(int(po_id),))

            # 4. สร้าง List ที่มีข้อมูลแค่ PO ใบเดียว
            single_po_data_list = [{
                'header': po_header_df.iloc[0].to_dict(),
                'items': po_items_df.to_dict('records')
            }]

            # 5. เรียกใช้ฟังก์ชันสร้าง PDF ตัวใหม่ แต่ส่งข้อมูลไปแค่ชุดเดียว
            po_document_generator.generate_multi_po_pdf(so_header_data, single_po_data_list)

        except Exception as e:
            messagebox.showerror("ผิดพลาดในการพิมพ์ PO", f"เกิดข้อผิดพลาด: {e}")
            traceback.print_exc()
    
    def _on_window_configure(self, event):
        """ปิด repaint ครั้งเดียวตอนเริ่มลาก แล้วใช้ poll แทน reschedule ทุก event"""
        if event.widget is not self:
            return
        if self._drag_job is not None:
            return  # กำลัง poll อยู่แล้ว ไม่ต้องทำอะไร
        try:
            hwnd = ctypes.windll.user32.GetAncestor(self.winfo_id(), 2)  # GA_ROOT=2
            if hwnd:
                self._drag_hwnd = hwnd
                ctypes.windll.user32.SendMessageW(hwnd, 0x000B, 0, 0)  # WM_SETREDRAW off
            self._drag_job = self.after(50, self._poll_drag_end)
        except Exception:
            pass

    def _poll_drag_end(self):
        """ตรวจสอบทุก 50ms ว่าปล่อยเมาส์แล้วหรือยัง"""
        try:
            left_down = ctypes.windll.user32.GetAsyncKeyState(0x01) & 0x8000  # VK_LBUTTON
            if left_down:
                self._drag_job = self.after(50, self._poll_drag_end)
                return
        except Exception:
            pass
        self._on_drag_end()

    def _on_drag_end(self):
        self._drag_job = None
        try:
            hwnd = self._drag_hwnd
            if hwnd:
                ctypes.windll.user32.SendMessageW(hwnd, 0x000B, 1, 0)  # WM_SETREDRAW on
                # RDW_INVALIDATE|RDW_ERASE|RDW_ALLCHILDREN|RDW_UPDATENOW
                ctypes.windll.user32.RedrawWindow(hwnd, None, None, 0x0001 | 0x0004 | 0x0080 | 0x0100)
        except Exception:
            pass

    def on_closing(self):
        print("Closing application...")

        # --- [1] หยุดการโต้ตอบกับ UI ทันที ---
        try:
            # หยุดรับ Event การปรับขนาดหน้าจอ (ตัวต้นเรื่องของ error 'update')
            self.unbind("<Configure>")
            # ซ่อนหน้าต่างทันที เพื่อไม่ให้ CustomTkinter พยายามวาดใหม่
            self.withdraw() 
        except Exception:
            pass

        # --- [2] ยกเลิก Timer ของเราเอง ---
        if self._resize_timer:
            try:
                self.after_cancel(self._resize_timer)
            except Exception:
                pass
            self._resize_timer = None

        if self.notification_poll_id:
            try:
                self.after_cancel(self.notification_poll_id)
            except Exception:
                pass
            self.notification_poll_id = None

        # --- [3] หยุด Thread เบื้องหลัง ---
        try:
            self.stop_background_threads.set()
        except Exception:
            pass
        
        # --- [4] ปิด Database ---
        if self.db_pool:
            try:
                self.db_pool.closeall()
                print("Database connection pool closed.")
            except Exception:
                pass
        
        if self.pg_engine:
            try:
                self.pg_engine.dispose()
            except Exception:
                pass

        # --- [5] ทำลายหน้าต่าง (ปิดท้ายสุด) ---
        try:
            self.quit()    # หยุด mainloop
            self.destroy() # ทำลาย widget
        except Exception:
            pass

    def clear_screen(self):
        """ล้างหน้าจอโดยการลบ Widget ทั้งหมดใน container"""
        for widget in self.container.winfo_children():
            widget.destroy()
    
    # ในไฟล์ main_app.py (Class AppContainer)

    def show_transport_admin_screen(self, user_key, user_name, user_role):
        """ฟังก์ชันสำหรับเปิดหน้าจอ Transport Admin"""
        try:
            # Import ไฟล์หน้าจอที่เราเพิ่งสร้าง
            from transport_admin_screen import TransportAdminScreen
            
            # เรียกใช้ show_screen ตามมาตรฐานเดิม
            self.show_screen(
                TransportAdminScreen, 
                app_container=self, 
                user_key=user_key
            )
        except ImportError:
            messagebox.showerror("Error", "ไม่พบไฟล์ transport_admin_screen.py\nกรุณาตรวจสอบว่าไฟล์ถูกสร้างแล้ว")
        except Exception as e:
            messagebox.showerror("Error", f"ไม่สามารถเปิดหน้าจอ Transport ได้: {e}")
    
    def show_sale_support_screen(self, user_key, user_name, user_role):
        """เปิดหน้าจอสำหรับ Sale Support (ฉบับแก้จอลอยซ้อนกัน)"""
        
        # 1. Import ไฟล์ที่ถูกต้อง
        from sales_proxy_screen import SalesProxyScreen 
        
        # 2. --- [จุดสำคัญ] ล้างหน้าจอเก่าออกให้หมดเกลี้ยง ---
        # วนลูปหา Widget ทุกตัวที่อยู่บนหน้าต่างหลัก (self) แล้วสั่งทำลายทิ้ง
        for widget in self.winfo_children():
            # (ข้ามพวกหน้าต่าง Pop-up ถ้ามี เพื่อไม่ให้ error)
            if isinstance(widget, tk.Toplevel): 
                continue
            widget.destroy()
        # ------------------------------------------------

        # 3. สร้างหน้าจอใหม่ (ใช้ master=self)
        self.current_screen = SalesProxyScreen(
            master=self, 
            app_container=self, 
            proxy_user_key=user_key, 
            proxy_user_name=user_name,
            user_role=user_role,
            role_to_proxy="Sale",
            show_logout_button=True
        )
        self.current_screen.pack(fill="both", expand=True)
    
    def sync_transport_cost_to_po(self, po_number):
        """
        ฟังก์ชันสำหรับเช็คค่ารถจากระบบขนส่ง (PX) ตามเลข PO
        """
        po_number = po_number.strip().upper()
        conn = self.get_connection()
        transport_cost = 0.0
        
        try:
            with conn.cursor() as cursor:
                # ค้นหา PX ที่อ้างถึง PO นี้ (ดึง transport_cost ที่เป็นยอดเต็มก่อนหัก)
                sql = """
                    SELECT id, transport_cost FROM transport_orders 
                    WHERE ref_po_number = %s AND status != 'Cancelled'
                    ORDER BY id DESC LIMIT 1
                """
                cursor.execute(sql, (po_number,))
                result = cursor.fetchone()
                
                if result:
                    px_id, cost = result
                    transport_cost = cost
                    
                    # ถ้าเจอ -> อัปเดตสถานะ PX เป็น 'Matched'
                    cursor.execute("UPDATE transport_orders SET status = 'Matched' WHERE id = %s", (px_id,))
                    conn.commit()
                    print(f"✅ Found Transport Cost: {transport_cost} for {po_number}")
                else:
                    print(f"ℹ️ Not found transport info for {po_number}")
                    
        except Exception as e:
            print(f"Error syncing transport: {e}")
            if conn: conn.rollback()
        finally:
            self.release_connection(conn)
            
        return transport_cost
        
if __name__ == "__main__":
    app = AppContainer()
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    app.mainloop()
