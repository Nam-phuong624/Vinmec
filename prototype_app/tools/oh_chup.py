"""OHDemo dùng riêng cho việc chụp ảnh: mở một cửa sổ ngoài màn hình, chụp trang hồ sơ theo PID, đóng.

  python tools/oh_chup.py mo                        -> in ra PID tiến trình OHDemo vừa mở
  python tools/oh_chup.py chup <pid> <PID> <ảnh>    -> mở hồ sơ PID (chỉ xem) trong cửa sổ đó rồi chụp
  python tools/oh_chup.py dong <pid>                -> đóng cửa sổ đó
Luôn chỉ làm việc với tiến trình <pid>, không đụng cửa sổ OH khác đang mở. Cần pywinauto, pywin32, Pillow.
"""
import ctypes
import os
import signal
import subprocess
import sys
import time
from pathlib import Path

sys.coinit_flags = 0
BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE / "RPA"))
import win32con          # noqa: E402
import win32gui          # noqa: E402
import win32process      # noqa: E402
import win32ui           # noqa: E402

TIEU_DE = "OH · Patient Profile — DEMO"


def cua_so(pid):
    ra = []

    def xet(h, _):
        if win32gui.IsWindowVisible(h) and win32gui.GetWindowText(h) == TIEU_DE and win32process.GetWindowThreadProcessId(h)[1] == pid:
            ra.append(h)
    win32gui.EnumWindows(xet, None)
    if not ra:
        sys.exit(f"Không thấy cửa sổ OH của tiến trình {pid}")
    return ra[0]


def tra_tieu_diem(h, truoc, giay=0.0):
    """Nếu cửa sổ OH thử đang giữ bàn phím thì trả lại cho cửa sổ người dùng đang làm việc (theo dõi trong `giay` giây)."""
    user32 = ctypes.windll.user32
    het = time.time() + giay
    while True:
        dang = user32.GetForegroundWindow()
        if dang == h and truoc and truoc != h and win32gui.IsWindow(truoc):
            minh, ho = ctypes.windll.kernel32.GetCurrentThreadId(), user32.GetWindowThreadProcessId(dang, None)
            user32.AttachThreadInput(minh, ho, True)
            user32.SetForegroundWindow(truoc)
            user32.AttachThreadInput(minh, ho, False)
        if time.time() >= het:
            return
        time.sleep(0.05)


def mo():
    truoc = ctypes.windll.user32.GetForegroundWindow()
    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = win32con.SW_SHOWNOACTIVATE
    p = subprocess.Popen([str(BASE / "OH_Demo" / "OHDemo.exe")], startupinfo=si, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=subprocess.DETACHED_PROCESS)
    h = None
    for _ in range(200):
        time.sleep(0.05)
        try:
            h = cua_so(p.pid)
            break
        except SystemExit:
            continue
    if not h:
        p.kill()
        sys.exit("OHDemo.exe không mở được cửa sổ")
    # đưa ra ngoài màn hình, không hiện trên thanh tác vụ (tránh bấm nhầm), không giành tiêu điểm
    win32gui.ShowWindow(h, win32con.SW_HIDE)
    kieu = win32gui.GetWindowLong(h, win32con.GWL_EXSTYLE)
    win32gui.SetWindowLong(h, win32con.GWL_EXSTYLE, (kieu | win32con.WS_EX_TOOLWINDOW | win32con.WS_EX_NOACTIVATE) & ~win32con.WS_EX_APPWINDOW)
    win32gui.ShowWindow(h, win32con.SW_SHOWNOACTIVATE)
    win32gui.SetWindowPos(h, win32con.HWND_BOTTOM, -3200, 40, 0, 0, win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE)
    tra_tieu_diem(h, truoc, 1.5)                      # OHDemo tự giành bàn phím khi mở: trả lại ngay
    print(p.pid)


def chup(pid, ma_ho_so, anh):
    from PIL import Image
    from rpa_tool import ohdemo_engine as oh
    h = cua_so(pid)
    truoc = ctypes.windll.user32.GetForegroundWindow()
    oh.find_window = lambda: h
    may = oh.OhDemoRPA()
    may.leave_edit()
    if may.search(ma_ho_so) != "view" or may.label("view-pid") != ma_ho_so:
        sys.exit(f"Không mở được hồ sơ {ma_ho_so}")
    # Cửa sổ ngoài màn hình không được vẽ đủ: đưa vào màn hình nhưng nằm DƯỚI mọi cửa sổ khác, vẽ lại, chụp rồi đưa ra.
    co_san = win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE
    win32gui.SetWindowPos(h, win32con.HWND_BOTTOM, 20, 20, 0, 0, co_san)
    win32gui.RedrawWindow(h, None, None, win32con.RDW_INVALIDATE | win32con.RDW_ERASE | win32con.RDW_ALLCHILDREN | win32con.RDW_UPDATENOW)
    tra_tieu_diem(h, truoc, 1.2)
    may.set_text("pid-search", ma_ho_so)              # ô tìm kiếm hiện đúng PID của hồ sơ đang chụp
    time.sleep(0.4)
    trai, tren, phai, duoi = win32gui.GetWindowRect(h)
    rong, cao = phai - trai, duoi - tren
    hdc = win32gui.GetWindowDC(h)
    nguon = win32ui.CreateDCFromHandle(hdc)
    bo_nho = nguon.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(nguon, rong, cao)
    bo_nho.SelectObject(bmp)
    try:
        ctypes.windll.user32.PrintWindow(h, bo_nho.GetSafeHdc(), 2)          # 2 = vẽ cả khi cửa sổ ở ngoài màn hình
        Image.frombuffer("RGB", (rong, cao), bmp.GetBitmapBits(True), "raw", "BGRX", 0, 1).save(anh)
    finally:
        win32gui.DeleteObject(bmp.GetHandle())
        bo_nho.DeleteDC()
        nguon.DeleteDC()
        win32gui.ReleaseDC(h, hdc)
        win32gui.SetWindowPos(h, win32con.HWND_BOTTOM, -3200, 40, 0, 0, co_san)
    with Image.open(anh) as hinh:
        if len(hinh.convert("L").resize((160, 100)).getcolors(16000)) < 40:        # gần như trống: chưa vẽ được chữ
            sys.exit("Ảnh chụp hồ sơ bị trống")
    print(f"đã lưu {Path(anh).name}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ctypes.windll.user32.SetProcessDPIAware()
    lenh = sys.argv[1] if len(sys.argv) > 1 else ""
    if lenh == "mo":
        mo()
    elif lenh == "chup" and len(sys.argv) == 5:
        chup(int(sys.argv[2]), sys.argv[3], sys.argv[4])
    elif lenh == "dong" and len(sys.argv) == 3:
        cua_so(int(sys.argv[2]))                                              # chỉ đóng đúng tiến trình OH đó
        os.kill(int(sys.argv[2]), signal.SIGTERM)
    else:
        sys.exit(__doc__)
    sys.stdout.flush()
    os._exit(0)
