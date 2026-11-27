"""แก้หน้าต่างย่อย (popup) เด้งผิดจอ — ติดตั้งครั้งเดียวที่หน้าต่างหลัก ใช้กับ popup ทุกตัวของโปรแกรม

หลักการ: ตอน popup แสดงครั้งแรก ถ้าจุดกึ่งกลางของมันไม่ได้อยู่บนจอเดียวกับหน้าต่างแม่ (คนละจอ หรือหลุดขอบจอ)
ให้ย้ายมากึ่งกลางหน้าต่างแม่ · อยู่ถูกจอแล้วไม่แตะ ตำแหน่งที่โค้ดเดิมจัดไว้จึงยังเหมือนเดิม
ใช้พิกเซลจริงผ่าน Windows API จึงไม่เพี้ยนกับการขยายหน้าจอ · ไม่ใช่ Windows ไม่ทำอะไร
"""
import ctypes
import sys
import tkinter as tk

CHECK_AFTER_MS = (60, 450)          # เช็กซ้ำเผื่อ popup จัดตำแหน่งตัวเองหลังแสดงแล้ว


def target_position(popup, parent, work):
    """popup, parent, work = (ซ้าย, บน, ขวา, ล่าง) พิกเซลจริง ; work = พื้นที่ใช้งานของจอที่หน้าต่างแม่อยู่
    คืน None ถ้า popup อยู่บนจอนั้นแล้ว ไม่งั้นคืน (x, y, กว้าง, สูง) กึ่งกลางหน้าต่างแม่และไม่ล้นจอ"""
    cx, cy = (popup[0] + popup[2]) // 2, (popup[1] + popup[3]) // 2
    if work[0] <= cx < work[2] and work[1] <= cy < work[3]:
        return None
    w = min(popup[2] - popup[0], work[2] - work[0])
    h = min(popup[3] - popup[1], work[3] - work[1])
    x = (parent[0] + parent[2] - w) // 2
    y = (parent[1] + parent[3] - h) // 2
    x = max(work[0], min(x, work[2] - w))
    y = max(work[1], min(y, work[3] - h))
    return x, y, w, h


if sys.platform == "win32":
    from ctypes import wintypes

    class _MonitorInfo(ctypes.Structure):
        _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT), ("rcWork", wintypes.RECT),
                    ("dwFlags", wintypes.DWORD)]

    _user32 = ctypes.WinDLL("user32")
    _user32.GetAncestor.restype = wintypes.HWND
    _user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
    _user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    _user32.MonitorFromWindow.restype = wintypes.HANDLE
    _user32.MonitorFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD]
    _user32.GetMonitorInfoW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_MonitorInfo)]
    _user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                     ctypes.c_int, wintypes.UINT]

    def _hwnd(widget):
        return _user32.GetAncestor(widget.winfo_id(), 2)            # GA_ROOT = กรอบหน้าต่างจริง

    def _rect(hwnd):
        r = wintypes.RECT()
        _user32.GetWindowRect(hwnd, ctypes.byref(r))
        return r.left, r.top, r.right, r.bottom

    def _work_area(hwnd):
        info = _MonitorInfo()
        info.cbSize = ctypes.sizeof(info)
        _user32.GetMonitorInfoW(_user32.MonitorFromWindow(hwnd, 2), ctypes.byref(info))   # 2 = จอที่ใกล้ที่สุด
        r = info.rcWork
        return r.left, r.top, r.right, r.bottom

    def _parent_window(win, root):
        """หน้าต่างแม่ที่มองเห็นอยู่ (ไล่ขึ้นไปเรื่อยๆ) ; ไม่มีเลยใช้หน้าต่างหลัก"""
        w = win.master
        while w is not None:
            top = w.winfo_toplevel()
            if top is not win and top.winfo_viewable() and top.state() != "iconic":
                return top
            w = top.master
        return root if root.winfo_viewable() else None

    def move_to_parent_screen(win, root):
        try:
            if not win.winfo_exists() or not win.winfo_viewable() or win.overrideredirect():
                return                  # dropdown / tooltip จัดตำแหน่งตามช่องกรอกอยู่แล้ว
            parent = _parent_window(win, root)
            if parent is None:
                return
            hwnd, parent_hwnd = _hwnd(win), _hwnd(parent)
            zoomed = win.state() == "zoomed"
            pos = target_position(_rect(hwnd), _rect(parent_hwnd), _work_area(parent_hwnd))
            if pos is None:
                return
            if zoomed:
                win.state("normal")
                win.update_idletasks()
            x, y, w, h = pos
            _user32.SetWindowPos(hwnd, None, x, y, w, h, 0x0004 | 0x0010)      # ไม่เปลี่ยนลำดับซ้อน / ไม่แย่งโฟกัส
            if zoomed:
                win.state("zoomed")
        except (tk.TclError, OSError):
            pass


def install(root):
    """ผูกกับ popup (Toplevel / CTkToplevel) ทุกตัวที่จะสร้างหลังจากนี้ — เช็กเฉพาะตอนแสดงครั้งแรก
    ผู้ใช้ลากหน้าต่างไปจออื่นเองได้ ไม่ถูกดึงกลับ"""
    if sys.platform != "win32":
        return

    def on_map(event):
        win = event.widget
        if not isinstance(win, tk.Toplevel) or getattr(win, "_screen_checked", False):
            return
        win._screen_checked = True
        for delay in CHECK_AFTER_MS:
            root.after(delay, move_to_parent_screen, win, root)

    root.bind_class("Toplevel", "<Map>", on_map, add="+")
