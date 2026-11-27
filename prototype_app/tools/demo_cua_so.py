"""Quản lý cửa sổ cho bản chạy demo tự động (tools/demo_tu_dong.mjs).

  python tools/demo_cua_so.py mo-oh                  -> mở một cửa sổ OHDemo riêng (hiện trên màn hình), in PID tiến trình
  python tools/demo_cua_so.py truoc <pid> [phong|thu|thuong]
                                                     -> đưa cửa sổ lớn nhất của tiến trình <pid> lên trước
                                                        (phong = phóng to, thu = thu nhỏ xuống thanh tác vụ)
  python tools/demo_cua_so.py trai <pid>             -> đặt cửa sổ của <pid> sang nửa trái màn hình (không nhỏ hơn cỡ tối thiểu
                                                        của cửa sổ), đưa lên trước; in mép phải theo điểm ảnh CSS (DPI 96)
  python tools/demo_cua_so.py dong <pid>             -> đóng tiến trình OHDemo <pid> (chỉ đúng tiến trình đó)
Chỉ làm việc với tiến trình được chỉ định, không đụng cửa sổ khác. Cần pywin32.
"""
import ctypes
import ctypes.wintypes
import os
import signal
import subprocess
import sys
import time
from pathlib import Path

import win32con
import win32gui
import win32process

BASE = Path(__file__).resolve().parents[1]
TIEU_DE_OH = "OH · Patient Profile — DEMO"
u32 = ctypes.windll.user32


def cua_so(pid, tieu_de=None):
    ra = []

    def xet(h, _):
        if (win32gui.IsWindowVisible(h) and win32gui.GetWindowText(h) and not win32gui.GetWindow(h, win32con.GW_OWNER)
                and win32process.GetWindowThreadProcessId(h)[1] == pid and (tieu_de is None or win32gui.GetWindowText(h) == tieu_de)):
            t, l, p, d = win32gui.GetWindowRect(h)
            ra.append(((p - t) * (d - l), h))
    win32gui.EnumWindows(xet, None)
    return max(ra)[1] if ra else None


def len_truoc(h, kieu="thuong"):
    if kieu == "thu":
        win32gui.ShowWindow(h, win32con.SW_MINIMIZE)
        return
    win32gui.ShowWindow(h, win32con.SW_MAXIMIZE if kieu == "phong" else (win32con.SW_RESTORE if win32gui.IsIconic(h) else win32con.SW_SHOW))
    # Windows chỉ cho tiến trình đang ở trước đổi cửa sổ trước: gắn vào luồng của cửa sổ đang ở trước rồi mới đổi
    u32.keybd_event(0x12, 0, 0, 0)                 # nhấn-thả Alt: cho phép SetForegroundWindow
    u32.keybd_event(0x12, 0, 2, 0)
    dang = u32.GetForegroundWindow()
    ho, minh = u32.GetWindowThreadProcessId(dang, None), ctypes.windll.kernel32.GetCurrentThreadId()
    u32.AttachThreadInput(minh, ho, True)
    try:
        win32gui.BringWindowToTop(h)
        u32.SetForegroundWindow(h)
    finally:
        u32.AttachThreadInput(minh, ho, False)


def nua_trai(h):
    """Đặt cửa sổ ở nửa trái vùng làm việc (trừ thanh tác vụ). Trả mép phải theo đơn vị 96 DPI (như trình duyệt)."""
    vung = ctypes.wintypes.RECT()
    u32.SystemParametersInfoW(0x0030, 0, ctypes.byref(vung), 0)          # SPI_GETWORKAREA (điểm ảnh thật)
    win32gui.ShowWindow(h, win32con.SW_RESTORE)
    win32gui.SetWindowPos(h, 0, vung.left, vung.top, (vung.right - vung.left) // 2, vung.bottom - vung.top, win32con.SWP_NOZORDER)
    len_truoc(h)
    phai = win32gui.GetWindowRect(h)[2]                                  # cửa sổ có cỡ tối thiểu: có thể rộng hơn nửa
    return round(phai * 96 / u32.GetDpiForWindow(h))


def mo_oh():
    p = subprocess.Popen([str(BASE / "OH_Demo" / "OHDemo.exe")], stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=subprocess.DETACHED_PROCESS)
    for _ in range(200):
        time.sleep(0.05)
        if cua_so(p.pid, TIEU_DE_OH):
            print(p.pid)
            return
    p.kill()
    sys.exit("OHDemo.exe không mở được cửa sổ")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ctypes.windll.user32.SetProcessDPIAware()
    lenh = sys.argv[1] if len(sys.argv) > 1 else ""
    if lenh == "mo-oh":
        mo_oh()
    elif lenh == "truoc" and len(sys.argv) in (3, 4):
        h = None
        for _ in range(60):
            h = cua_so(int(sys.argv[2]))
            if h:
                break
            time.sleep(0.1)
        if not h:
            sys.exit(f"Không thấy cửa sổ của tiến trình {sys.argv[2]}")
        len_truoc(h, sys.argv[3] if len(sys.argv) == 4 else "thuong")
    elif lenh == "trai" and len(sys.argv) == 3:
        h = cua_so(int(sys.argv[2]))
        if not h:
            sys.exit(f"Không thấy cửa sổ của tiến trình {sys.argv[2]}")
        print(nua_trai(h))
    elif lenh == "dong" and len(sys.argv) == 3:
        if cua_so(int(sys.argv[2]), TIEU_DE_OH):            # chỉ đóng nếu đúng là cửa sổ OHDemo
            os.kill(int(sys.argv[2]), signal.SIGTERM)
    else:
        sys.exit(__doc__)
    sys.stdout.flush()
    os._exit(0)
