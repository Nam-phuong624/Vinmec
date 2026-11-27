# -*- coding: utf-8 -*-
"""Chạy app và đưa giao diện lên điện thoại Android qua CÁP USB (không cần Wi-Fi).

Cách hoạt động: `adb reverse` tạo đường hầm qua cáp USB, để trình duyệt trên điện thoại mở
http://localhost:PORT/ là vào đúng server đang chạy trên máy tính. Dữ liệu điền trên điện thoại gửi qua cáp
về máy tính và được lưu vào data/khai_bao.json như khi nhập trên máy tính.
Server chỉ nghe ở 127.0.0.1 nên KHÔNG mở ra mạng LAN: chỉ máy tính này và điện thoại cắm cáp truy cập được.

Chuẩn bị (một lần):
  1. Cài adb:  winget install Google.PlatformTools   (script cũng tự tìm adb trong PATH, ANDROID_HOME, WinGet)
  2. Điện thoại: Cài đặt > Giới thiệu điện thoại > bấm 7 lần "Số bản dựng" để bật Tùy chọn nhà phát triển,
     rồi bật "Gỡ lỗi USB". Cắm cáp (cáp có truyền dữ liệu) và bấm "Cho phép" khi điện thoại hỏi.

Chạy (từ thư mục prototype_app):
    python tools/chay_qua_usb.py
    python tools/chay_qua_usb.py --port 8080 --khong-mo     (không tự mở trình duyệt trên điện thoại)
    python tools/chay_qua_usb.py --may R58M123ABC           (chọn máy khi cắm nhiều điện thoại)
Nhấn Ctrl+C để dừng; script gỡ đường hầm USB và tắt server.

iPhone: không có tính năng tương đương adb reverse. Dùng "Chia sẻ Internet qua USB" của iPhone, chạy
`python server.py --host <địa chỉ IP của máy tính trên mạng USB>` rồi mở địa chỉ đó trên iPhone (xem README).
"""
import argparse
import glob
import os
import shutil
import signal
import socket
import subprocess
import sys
import threading
import time
from pathlib import Path

APP = Path(__file__).resolve().parents[1]


def tim_adb(chi_dinh=None):
    if chi_dinh:
        return chi_dinh if Path(chi_dinh).exists() or shutil.which(chi_dinh) else None
    cand = [os.environ.get("ADB"), shutil.which("adb")]
    for env in ("ANDROID_HOME", "ANDROID_SDK_ROOT"):
        if os.environ.get(env):
            cand.append(str(Path(os.environ[env]) / "platform-tools" / "adb.exe"))
    local = os.environ.get("LOCALAPPDATA")
    if local:
        cand += glob.glob(str(Path(local) / "Microsoft" / "WinGet" / "Packages" / "Google.PlatformTools*" / "platform-tools" / "adb.exe"))
    return next((c for c in cand if c and Path(c).exists()), None)


def adb(adb_exe, *args, serial=None, timeout=15):
    cmd = [adb_exe] + (["-s", serial] if serial else []) + list(args)
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout)
        return r.returncode, (r.stdout or "") + (r.stderr or "")
    except (subprocess.TimeoutExpired, OSError) as e:
        return 1, str(e)


def liet_ke_may(adb_exe):
    """[(serial, trạng thái)] từ `adb devices`: device / unauthorized / offline..."""
    _, out = adb(adb_exe, "devices")
    may = []
    for line in out.splitlines()[1:]:
        p = line.split()
        if len(p) >= 2 and not line.startswith("*"):
            may.append((p[0], p[1]))
    return may


def cong_dang_dung(port):
    with socket.socket() as s:
        s.settimeout(0.5)
        return s.connect_ex(("127.0.0.1", port)) == 0


def doi_may(adb_exe, chon, toi_da):
    """Chờ tới khi có đúng một điện thoại ở trạng thái 'device'. Trả về serial hoặc None nếu hết giờ."""
    bat_dau, da_nhac = time.time(), set()

    def nhac(khoa, msg):
        if khoa not in da_nhac:
            da_nhac.add(khoa)
            print(msg, flush=True)

    while True:
        may = liet_ke_may(adb_exe)
        if chon:
            may = [m for m in may if m[0] == chon]
        san_sang = [m for m in may if m[1] == "device"]
        if len(san_sang) == 1:
            return san_sang[0][0]
        if len(san_sang) > 1:
            nhac("nhieu", "Có nhiều điện thoại cùng cắm: " + ", ".join(m[0] for m in san_sang) + ". Chạy lại với --may <số seri>.")
            return None
        if any(m[1] == "unauthorized" for m in may):
            nhac("unauth", "Điện thoại chưa cho phép máy tính này: nhìn màn hình điện thoại và bấm \"Cho phép\" (tích \"Luôn cho phép\").")
        elif any(m[1] == "offline" for m in may):
            nhac("offline", "Điện thoại đang ở trạng thái offline: rút cáp cắm lại, hoặc tắt/bật Gỡ lỗi USB.")
        else:
            nhac("none", "Chưa thấy điện thoại. Kiểm tra: (1) đã bật Gỡ lỗi USB, (2) cáp có truyền dữ liệu, (3) đã bấm Cho phép trên điện thoại. Đang chờ…")
        if toi_da and time.time() - bat_dau >= toi_da:
            return None
        time.sleep(2)


def dung_duong_ham(adb_exe, serial, port):
    return adb(adb_exe, "reverse", f"tcp:{port}", f"tcp:{port}", serial=serial)


def con_duong_ham(adb_exe, serial, port):
    rc, out = adb(adb_exe, "reverse", "--list", serial=serial)
    return rc == 0 and f"tcp:{port}" in out


def giam_sat(adb_exe, serial, port, dung):
    """Giữ đường hầm: cáp rút/cắm lại hoặc adb khởi động lại thì tự dựng lại."""
    mat = False
    while not dung.wait(3):
        co_may = any(s == serial and st == "device" for s, st in liet_ke_may(adb_exe))
        if not co_may:
            if not mat:
                print("[USB] Mất kết nối điện thoại. Cắm lại cáp để tiếp tục (dữ liệu đã lưu không bị ảnh hưởng).", flush=True)
            mat = True
            continue
        if mat or not con_duong_ham(adb_exe, serial, port):
            rc, out = dung_duong_ham(adb_exe, serial, port)
            print("[USB] Đã kết nối lại điện thoại." if rc == 0 else f"[USB] Không dựng lại được đường hầm: {out.strip()}", flush=True)
            mat = rc != 0


def main():
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--port", type=int, default=8000)
    ap.add_argument("--adb", help="đường dẫn adb (mặc định tự tìm)")
    ap.add_argument("--may", help="số seri điện thoại (khi cắm nhiều máy)")
    ap.add_argument("--khong-mo", action="store_true", help="không tự mở trình duyệt trên điện thoại")
    ap.add_argument("--cho-toi-da", type=int, default=0, metavar="GIÂY", help="chờ điện thoại tối đa N giây rồi thoát (0 = chờ mãi)")
    ap.add_argument("--db", help="file lưu khai báo (mặc định data/khai_bao.json)")
    a = ap.parse_args()

    adb_exe = tim_adb(a.adb)
    if not adb_exe:
        sys.exit("Không tìm thấy adb. Cài bằng:  winget install Google.PlatformTools  (hoặc đặt biến ADB / --adb).")
    if cong_dang_dung(a.port):
        sys.exit(f"Cổng {a.port} đang được dùng (có thể app đang chạy). Tắt nó hoặc chọn --port khác.")

    print(f"adb: {adb_exe}")
    adb(adb_exe, "start-server")
    serial = doi_may(adb_exe, a.may, a.cho_toi_da)
    if not serial:
        sys.exit(2)
    print(f"Điện thoại: {serial}")

    rc, out = dung_duong_ham(adb_exe, serial, a.port)
    if rc != 0:
        sys.exit(f"Không dựng được đường hầm USB: {out.strip()}")

    cmd = [sys.executable, "-I", str(APP / "server.py"), "--host", "127.0.0.1", "--port", str(a.port)]
    if a.db:
        cmd += ["--db", a.db]
    server = subprocess.Popen(cmd)
    dung = threading.Event()

    def thoat(*_):
        raise KeyboardInterrupt

    signal.signal(signal.SIGINT, thoat)
    signal.signal(signal.SIGTERM, thoat)
    if hasattr(signal, "SIGBREAK"):
        signal.signal(signal.SIGBREAK, thoat)
    try:
        for _ in range(50):  # chờ server sẵn sàng
            if server.poll() is not None:
                sys.exit("Server không khởi động được.")
            if cong_dang_dung(a.port):
                break
            time.sleep(0.2)
        url = f"http://localhost:{a.port}/"
        print(f"\nĐã nối USB. Trên điện thoại mở:  {url}")
        if not a.khong_mo:
            rc, out = adb(adb_exe, "shell", "am", "start", "-a", "android.intent.action.VIEW", "-d", url, serial=serial)
            print("Đã mở app trên điện thoại." if rc == 0 else f"Chưa tự mở được trình duyệt ({out.strip()}); hãy tự gõ địa chỉ trên.")
        print("Nhấn Ctrl+C để dừng.\n", flush=True)
        threading.Thread(target=giam_sat, args=(adb_exe, serial, a.port, dung), daemon=True).start()
        while server.poll() is None:
            time.sleep(0.5)
        print("Server đã dừng.")
    except KeyboardInterrupt:
        print("\nĐang dừng…")
    finally:
        dung.set()
        adb(adb_exe, "reverse", "--remove", f"tcp:{a.port}", serial=serial)
        if server.poll() is None:
            server.terminate()
            try:
                server.wait(5)
            except subprocess.TimeoutExpired:
                server.kill()
        print("Đã gỡ đường hầm USB và tắt server.")


if __name__ == "__main__":
    main()
