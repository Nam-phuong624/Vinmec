"""Dựng video mô tả luồng hoạt động app từ bộ ảnh của tools/chup_video.mjs (không có âm thanh).

Dùng:  python tools/dung_video.py [thư mục ảnh] [file video]
       mặc định: screen-app/screen-video  ->  screen-app/screen-video/video_luong_hoat_dong.mp4
Cần Pillow, numpy và imageio-ffmpeg (cung cấp ffmpeg). Video 1920x1080, 25 khung hình/giây, H.264.

Mỗi ảnh là một cảnh: ảnh app bên trái; bên phải là phần, bước và mô tả (lấy từ mo_ta.txt); các vùng trong vung.json
được khoanh và đánh số, ghi chú tương ứng ở bên phải. Có màn giới thiệu, màn mở đầu từng phần và màn kết.
"""
import json
import subprocess
import sys
import textwrap
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFont

BASE = Path(__file__).resolve().parents[1]
VW, VH, FPS = 1920, 1080, 25
AW, AH = 1440, 900                          # cỡ ảnh app
AX, AY = 36, 140                            # vị trí ảnh trong khung video
PX = AX + AW + 32                           # cột ghi chú bên phải
TEAL, TEAL_DAM, NEN, MUC, MUC2 = (11, 122, 115), (7, 85, 80), (236, 243, 241), (18, 48, 45), (74, 97, 94)
CAM = (245, 130, 32)                        # màu khung khoanh vùng
FONT_DIR = Path("C:/Windows/Fonts")


def font(cd, dam=False):
    for ten in (("segoeuib.ttf", "arialbd.ttf") if dam else ("segoeui.ttf", "arial.ttf")):
        if (FONT_DIR / ten).exists():
            return ImageFont.truetype(str(FONT_DIR / ten), cd)
    return ImageFont.load_default()


F = {k: font(*v) for k, v in {"h1": (64, True), "h2": (44, True), "h3": (30, True), "b": (26, False), "bd": (26, True),
                               "nho": (22, False), "nhod": (22, True), "so": (20, True)}.items()}

PHAN = {
    "khach": ("1", "Khách hàng khai báo", "Nhân viên công ty tự khai trên điện thoại hoặc máy tính bảng",
              ["Thông tin cá nhân và công ty", "Giấy tờ, địa chỉ thường trú và nơi ở hiện tại", "Tiền sử gia đình và 22 câu tiền sử bản thân",
               "Xem lại, đồng ý sử dụng thông tin rồi gửi", "Nhận mã vạch để đưa nhân viên quét"]),
    "cong-ty": ("2", "Quản lý của công ty", "Theo dõi nhân viên nào đã khai báo (không xem được thông tin sức khỏe)",
                ["Đăng nhập tài khoản công ty", "Danh sách, tìm theo họ tên, lọc ngày gửi", "Xem chi tiết từng người",
                 "Xuất Excel, gửi đường dẫn / mã QR khai báo"]),
    "benh-vien": ("3", "Quản lý của bệnh viện", "Tiếp nhận, đưa hồ sơ vào OH và in phiếu khám",
                  ["Danh sách đăng ký trong ngày của mọi công ty", "Điện thoại quét mã vạch → tìm đúng khách",
                   "“Tạo danh sách”: RPA tự đưa vào OH, OH cấp PID", "In phiếu khám đã điền sẵn thông tin và PID", "Tải Excel cho RPA khi cần"]),
}
PHAN["dien-thoai"] = PHAN["benh-vien"]


def ve_chu(d, xy, chu, f, mau=MUC, rong=None, cach=8):
    """Viết chữ, tự xuống dòng theo bề rộng. Trả tọa độ y sau dòng cuối."""
    x, y = xy
    dong = []
    for doan in str(chu).split("\n"):
        tu, hang = doan.split(" "), ""
        for t in tu:
            thu = (hang + " " + t).strip()
            if rong and d.textlength(thu, font=f) > rong and hang:
                dong.append(hang)
                hang = t
            else:
                hang = thu
        dong.append(hang)
    cao = f.getbbox("Ấy")[3] + cach
    for h in dong:
        d.text((x, y), h, font=f, fill=mau)
        y += cao
    return y


def khung(nen=NEN):
    im = Image.new("RGB", (VW, VH), nen)
    return im, ImageDraw.Draw(im)


def logo(cao):
    p = BASE / "web" / "logo-vinmec.png"
    if not p.exists():
        return None
    im = Image.open(p).convert("RGBA")
    return im.resize((round(im.width * cao / im.height), cao), Image.LANCZOS)


def man_gioi_thieu():
    im, d = khung((255, 255, 255))
    lg = logo(170)
    if lg:
        im.paste(lg, ((VW - lg.width) // 2, 110), lg)
    d.text((VW // 2, 330), "Bệnh viện đa khoa quốc tế Vinmec", font=F["h3"], fill=MUC2, anchor="mm")
    d.text((VW // 2, 430), "App khai báo thông tin khám sức khỏe", font=F["h1"], fill=TEAL_DAM, anchor="mm")
    d.text((VW // 2, 505), "Mô tả luồng hoạt động · dữ liệu giả lập", font=F["b"], fill=MUC2, anchor="mm")
    o = [("1", "Khách hàng", "khai báo, nhận mã vạch"), ("2", "Quản lý công ty", "theo dõi người đã khai"),
         ("3", "Quản lý bệnh viện", "quét mã · đưa vào OH · in phiếu")]
    w, gap = 470, 60
    x0 = (VW - (3 * w + 2 * gap)) // 2
    for i, (so, t, m) in enumerate(o):
        x = x0 + i * (w + gap)
        d.rounded_rectangle((x, 620, x + w, 820), 22, fill=NEN, outline=TEAL, width=3)
        d.ellipse((x + 24, 648, x + 84, 708), fill=TEAL)
        d.text((x + 54, 678), so, font=F["h3"], fill="white", anchor="mm")
        d.text((x + 104, 660), t, font=F["h3"], fill=MUC)
        ve_chu(d, (x + 104, 712), m, F["b"], MUC2, rong=w - 130)
        if i < 2:
            d.text((x + w + gap // 2, 720), "→", font=F["h2"], fill=TEAL, anchor="mm")
    d.text((VW // 2, 930), "Mỗi bước gồm màn hình trước khi điền và sau khi điền · các vùng quan trọng được khoanh màu cam",
           font=F["nho"], fill=MUC2, anchor="mm")
    return im


def man_phan(ma):
    so, ten, phu, y = PHAN[ma]
    im, d = khung(TEAL)
    d.text((140, 250), f"Phần {so}", font=F["h3"], fill=(190, 230, 225))
    d.text((140, 300), ten, font=ImageFont.truetype(str(FONT_DIR / "segoeuib.ttf"), 84) if (FONT_DIR / "segoeuib.ttf").exists() else F["h1"], fill="white")
    d.text((140, 420), phu, font=F["b"], fill=(220, 240, 237))
    yy = 520
    for i, t in enumerate(y, 1):
        d.ellipse((140, yy, 186, yy + 46), fill="white")
        d.text((163, yy + 23), str(i), font=F["nhod"], fill=TEAL_DAM, anchor="mm")
        d.text((210, yy + 5), t, font=F["h3"], fill="white")
        yy += 74
    return im


def man_ket(so_anh):
    im, d = khung((255, 255, 255))
    lg = logo(120)
    if lg:
        im.paste(lg, ((VW - lg.width) // 2, 120), lg)
    d.text((VW // 2, 330), "Tóm tắt luồng hoạt động", font=F["h1"], fill=TEAL_DAM, anchor="mm")
    y = [("Khách hàng", "khai báo 6 bước → đồng ý → nhận mã vạch"),
         ("Quản lý công ty", "xem danh sách đã khai, xuất Excel, gửi đường dẫn khai báo"),
         ("Bệnh viện", "quét mã vạch → tìm khách → “Tạo danh sách” vào OH (có PID) → in phiếu khám"),
         ("Dữ liệu", "lưu trên máy chủ bệnh viện; công ty không xem được thông tin sức khỏe")]
    yy = 440
    for t, m in y:
        d.rounded_rectangle((330, yy, VW - 330, yy + 84), 18, fill=NEN)
        d.text((370, yy + 42), t, font=F["h3"], fill=TEAL_DAM, anchor="lm")
        d.text((700, yy + 42), m, font=F["b"], fill=MUC, anchor="lm")
        yy += 104
    d.text((VW // 2, 1000), f"{so_anh} màn hình · dữ liệu giả lập · prototype", font=F["nho"], fill=MUC2, anchor="mm")
    return im


def doc_vung(thu):
    vung = json.loads((thu / "vung.json").read_text(encoding="utf-8")) if (thu / "vung.json").exists() else {}
    bd = json.loads((thu / "bien_doi.json").read_text(encoding="utf-8")) if (thu / "bien_doi.json").exists() else {}
    out = {}
    for ten, v in vung.items():
        tl = v.get("ti_le", 1)
        k, ox, oy = bd.get(ten, [1, 0, 0])
        out[ten] = [([(r["x"] * tl * k + ox, r["y"] * tl * k + oy, r["w"] * tl * k, r["h"] * tl * k) for r in g["khung"]], g["nhan"])
                    for g in v["vung"]]
    return out


def man_anh(anh, ten, mo, so_thu_tu, tong, vung, khoanh):
    """Một cảnh. khoanh=False: chưa vẽ khung (để hiện dần)."""
    ma = ten.split("_")[1]
    so, ten_phan = PHAN[ma][0], PHAN[ma][1]
    im, d = khung()
    d.rectangle((0, 0, VW, 110), fill=TEAL)
    d.text((AX, 55), f"Phần {so} · {ten_phan}", font=F["h2"], fill="white", anchor="lm")
    d.text((VW - 40, 55), f"{so_thu_tu}/{tong}", font=F["h3"], fill=(200, 235, 230), anchor="rm")
    d.rectangle((0, 106, round(VW * so_thu_tu / tong), 110), fill=(250, 200, 80))
    d.rounded_rectangle((AX - 6, AY - 6, AX + AW + 6, AY + AH + 6), 10, fill=(200, 214, 211))
    im.paste(anh, (AX, AY))
    # cột ghi chú
    buoc, _, tt = mo.partition(" — ")
    y = ve_chu(d, (PX, AY), buoc, F["h3"], TEAL_DAM, rong=VW - PX - 30, cach=6)
    if tt:
        y = ve_chu(d, (PX, y + 6), tt, F["b"], MUC, rong=VW - PX - 30)
    trang_thai = "TRƯỚC KHI ĐIỀN" if "_trong" in ten else ("SAU KHI ĐIỀN / THAO TÁC" if any(x in ten for x in ("_da-", "_chon")) else None)
    if trang_thai:
        y += 16
        w = d.textlength(trang_thai, font=F["nhod"]) + 28
        d.rounded_rectangle((PX, y, PX + w, y + 40), 20, fill=(253, 236, 200) if "TRƯỚC" in trang_thai else (214, 240, 222))
        d.text((PX + 14, y + 20), trang_thai, font=F["nhod"], fill=(140, 80, 0) if "TRƯỚC" in trang_thai else (20, 90, 45), anchor="lm")
        y += 56
    if vung and khoanh:
        y += 10
        for i, (khung_ds, nhan) in enumerate(vung, 1):
            for j, (x, yy, w, h) in enumerate(khung_ds):
                # bo sát phần tử: lề 3px, không vượt khỏi ảnh
                x1, y1 = max(AX, x + AX - 3), max(AY, yy + AY - 3)
                x2, y2 = min(AX + AW, x + AX + w + 3), min(AY + AH, yy + AY + h + 3)
                d.rounded_rectangle((x1, y1, x2, y2), 8, outline=CAM, width=4)
                if j == 0:
                    cx, cy = max(AX + 18, x1), max(AY + 18, y1)
                    d.ellipse((cx - 18, cy - 18, cx + 18, cy + 18), fill=CAM, outline="white", width=3)
                    d.text((cx, cy), str(i), font=F["so"], fill="white", anchor="mm")
            d.ellipse((PX, y, PX + 38, y + 38), fill=CAM)
            d.text((PX + 19, y + 19), str(i), font=F["so"], fill="white", anchor="mm")
            y = ve_chu(d, (PX + 52, y + 2), nhan, F["b"], MUC, rong=VW - PX - 90) + 14
    return im


def main():
    thu = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "screen-app" / "screen-video"
    ra = Path(sys.argv[2]) if len(sys.argv) > 2 else thu / "video_luong_hoat_dong.mp4"
    sys.stdout.reconfigure(encoding="utf-8")
    mo_ta = {}
    for dong in (thu / "mo_ta.txt").read_text(encoding="utf-8-sig").splitlines()[1:]:
        if "\t" in dong:
            a, b = dong.split("\t", 1)
            mo_ta[a] = b
    anh = sorted(p for p in thu.glob("[0-9][0-9][0-9]_*.png"))
    if not anh:
        sys.exit(f"Không có ảnh NNN_*.png trong {thu}. Chạy node tools/chup_video.mjs trước.")
    vung = doc_vung(thu)

    import imageio_ffmpeg
    ff = subprocess.Popen([imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{VW}x{VH}",
                           "-r", str(FPS), "-i", "-", "-an", "-c:v", "libx264", "-preset", "medium", "-crf", "20", "-pix_fmt", "yuv420p",
                           "-movflags", "+faststart", str(ra)], stdin=subprocess.PIPE)
    truoc = None
    tong_giay = 0.0

    def phat(khung_a, giay, khung_b=None, luc_b=0.0, chuyen=0.4):
        """Ghi một cảnh: chuyển mờ từ cảnh trước, rồi (nếu có) hiện dần khung_b từ giây luc_b."""
        nonlocal truoc, tong_giay
        a = np.asarray(khung_a, dtype=np.float32)
        b = np.asarray(khung_b, dtype=np.float32) if khung_b is not None else None
        n = round(giay * FPS)
        for i in range(n):
            t = i / FPS
            f = a
            if b is not None and t >= luc_b:
                f = a + (b - a) * min(1.0, (t - luc_b) / 0.35)
            if truoc is not None and t < chuyen:
                f = truoc + (f - truoc) * (t / chuyen)
            ff.stdin.write(np.clip(f, 0, 255).astype(np.uint8).tobytes())
        truoc = (b if b is not None else a)
        tong_giay += giay

    phat(man_gioi_thieu(), 5.0)
    phan_truoc = None
    for i, p in enumerate(anh, 1):
        ma = p.name.split("_")[1]
        nhom = "benh-vien" if ma == "dien-thoai" else ma
        if nhom != phan_truoc:
            phat(man_phan(nhom), 3.5)
            phan_truoc = nhom
        hinh = Image.open(p).convert("RGB")
        if hinh.size != (AW, AH):
            hinh = hinh.resize((AW, AH), Image.LANCZOS)
        v = vung.get(p.name, [])
        mo = mo_ta.get(p.name, p.stem)
        a = man_anh(hinh, p.name, mo, i, len(anh), v, False)
        if v:
            phat(a, 2.6 + 1.0 * len(v), man_anh(hinh, p.name, mo, i, len(anh), v, True), 0.9)
        else:
            phat(a, 3.2)
        print(f"  {p.name}", flush=True)
    phat(man_ket(len(anh)), 5.0)
    ff.stdin.close()
    if ff.wait():
        sys.exit("ffmpeg báo lỗi khi ghi video")
    print(f"Xong: {ra} · {len(anh)} ảnh · dài {int(tong_giay // 60)} phút {round(tong_giay % 60)} giây")


if __name__ == "__main__":
    main()
