"""Camera điện thoại GIẢ LẬP cho trang mô phỏng /user (dùng trong tools/demo_tu_dong.mjs, phần 4).

Tạo từng khung hình như camera đặt ở quầy đang nhìn xuống mặt quầy: điện thoại của khách (màn hình có mã vạch đăng ký) được đưa
vào giữa khung, giữ yên vài giây rồi rút ra. Mỗi khung gửi lên máy chủ đúng như trang camera của điện thoại thật
(POST /api/mo-phong/khung, cookie ghép camera); máy chủ tự đọc mã vạch trong hình.

  python tools/demo_camera_gia.py <url ghép camera> --anh <ảnh màn hình điện thoại.png> --vung x,y,w,h [--giay 16] [--giu 10]
  python tools/demo_camera_gia.py <url ghép camera> --ma KS-0004            (không có ảnh: tự vẽ màn hình có mã vạch)
  python tools/demo_camera_gia.py --thu <thư mục>  --ma KS-0004               (chỉ lưu vài khung ra thư mục để xem)
<url ghép camera> là đường dẫn https://<máy>:<cổng>/camera?c=<mã> mà server in ra / trang /user hiện. Kết nối luôn qua 127.0.0.1.
In ra "MA <mã>" khi máy chủ đọc được mã. Cần Pillow, numpy, zxing-cpp.
"""
import argparse
import http.client
import io
import json
import math
import random
import ssl
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

BASE = Path(__file__).resolve().parents[1]
W, H = 960, 720                       # cỡ khung hình gửi lên (như camera điện thoại sau khi thu nhỏ)
FPS = 6


def font(co, dam=False):
    for ten in (["segoeuib.ttf", "arialbd.ttf"] if dam else ["segoeui.ttf", "arial.ttf"]):
        try:
            return ImageFont.truetype(ten, co)
        except OSError:
            continue
    return ImageFont.load_default()


def man_hinh_tu_ve(ma):
    """Màn hình điện thoại khi không có ảnh chụp: tiêu đề + mã vạch Code128 của mã đăng ký. Trả (ảnh, vùng mã vạch)."""
    import zxingcpp
    anh = Image.new("RGB", (520, 900), "white")
    g = ImageDraw.Draw(anh)
    g.rectangle([0, 0, 520, 92], fill=(11, 122, 115))
    g.text((26, 28), "Gửi thông tin thành công", font=font(30, True), fill="white")
    g.text((26, 130), "Đưa mã vạch này cho nhân viên", font=font(24), fill=(40, 60, 58))
    g.text((26, 164), "hoặc quét tại quầy tự in phiếu", font=font(24), fill=(40, 60, 58))
    vach = Image.fromarray(np.asarray(zxingcpp.create_barcode(ma, zxingcpp.BarcodeFormat.Code128).to_image(scale=4))).convert("RGB")
    vach = vach.resize((440, 190), Image.NEAREST)
    anh.paste(vach, (40, 260))
    g.text((26, 500), "Mã đăng ký", font=font(22), fill=(90, 110, 108))
    g.text((26, 530), ma, font=font(40, True), fill=(20, 40, 38))
    return anh, (40, 260, 440, 190)


def nen_quay():
    """Mặt quầy (gỗ sáng) + mép quầy, nhiễu nhẹ như ảnh camera."""
    y = np.linspace(0, 1, H)[:, None]
    x = np.linspace(0, 1, W)[None, :]
    r = 196 - 26 * y + 3 * np.sin(x * 40 + y * 3)
    g = 178 - 26 * y + 2.5 * np.sin(x * 40 + y * 3)
    b = 150 - 22 * y + 2 * np.sin(x * 40 + y * 3)
    a = np.stack([r + 0 * x, g + 0 * x, b + 0 * x], -1)
    a[: int(H * 0.08)] *= 0.55                                      # mép quầy phía trên tối hơn
    a += np.random.default_rng(1).normal(0, 3.5, a.shape)
    return Image.fromarray(np.clip(a, 0, 255).astype(np.uint8))


def dien_thoai(man, vung):
    """Ghép màn hình vào thân điện thoại (viền đen bo góc). Trả (ảnh RGBA, tâm mã vạch trong ảnh)."""
    x, y, w, h = vung
    tl = 470 / w                                                    # mã vạch rộng khoảng 470 điểm ảnh trong khung hình
    man = man.resize((round(man.width * tl), round(man.height * tl)), Image.LANCZOS)
    vien = 22
    than = Image.new("RGBA", (man.width + 2 * vien, man.height + 2 * vien + 40), (0, 0, 0, 0))
    g = ImageDraw.Draw(than)
    g.rounded_rectangle([0, 0, than.width - 1, than.height - 1], radius=58, fill=(24, 26, 30, 255))
    than.paste(man, (vien, vien + 20))
    g.rounded_rectangle([than.width // 2 - 60, 10, than.width // 2 + 60, 22], radius=6, fill=(50, 52, 58, 255))
    return than, (vien + (x + w / 2) * tl, vien + 20 + (y + h / 2) * tl)


def cham(t):
    return 1 - (1 - t) ** 3


def khung(nen, than, tam, t, giu):
    """Khung hình tại thời điểm t (giây): đưa vào (0,6–2,6 s), giữ yên tới giây `giu`, rút ra trong 1,4 s, sau đó mặt quầy trống."""
    vao, ra = 2.6, 1.4
    if t < 0.6:
        hien = None                                                 # chưa có gì trước camera
    elif t < vao:
        k = cham((t - 0.6) / (vao - 0.6))
        hien = (1 - k, 9 * (1 - k) + 1.5, 1 - k)
    elif t < giu:
        hien = (0, 1.5, 0)
    elif t < giu + ra:
        k = ((t - giu) / ra) ** 2
        hien = (-k, 1.5 - 6 * k, k)
    else:
        hien = None
    anh = nen.copy()
    if hien:
        lech, goc, mo = hien
        quay = than.rotate(goc, resample=Image.BICUBIC, expand=True)
        # tâm mã vạch sau khi xoay
        cx, cy = than.width / 2, than.height / 2
        a = math.radians(-goc)
        dx, dy = tam[0] - cx, tam[1] - cy
        tx = quay.width / 2 + dx * math.cos(a) - dy * math.sin(a)
        ty = quay.height / 2 + dx * math.sin(a) + dy * math.cos(a)
        run = 2.2 * math.sin(t * 7.3) + 1.4 * math.sin(t * 3.1)      # tay hơi rung
        dich_x = W / 2 - tx + lech * 640 + run
        dich_y = H / 2 - ty + lech * 520 + 1.6 * math.cos(t * 5.7)
        bong = Image.new("RGBA", quay.size, (0, 0, 0, 0))
        bong.paste((0, 0, 0, 90), mask=quay.split()[3])
        bong = bong.filter(ImageFilter.GaussianBlur(14))
        anh.paste(bong, (round(dich_x + 18), round(dich_y + 24)), bong)
        if mo > 0.02:
            quay = quay.filter(ImageFilter.GaussianBlur(3.5 * mo))  # nhòe khi đang di chuyển
        anh.paste(quay, (round(dich_x), round(dich_y)), quay)
    return anh


def jpeg(anh):
    o = io.BytesIO()
    anh.save(o, "JPEG", quality=78)
    return o.getvalue()


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("url", nargs="?")
    ap.add_argument("--anh")
    ap.add_argument("--vung")
    ap.add_argument("--ma", default="KS-0001")
    ap.add_argument("--giay", type=float, default=16, help="gửi khung hình trong bao nhiêu giây")
    ap.add_argument("--giu", type=float, default=10, help="giây bắt đầu rút điện thoại ra")
    ap.add_argument("--thu")
    a = ap.parse_args()
    random.seed(1)
    if a.anh and a.vung:
        man, vung = Image.open(a.anh).convert("RGB"), tuple(float(v) for v in a.vung.split(","))
    else:
        man, vung = man_hinh_tu_ve(a.ma)
    nen = nen_quay()
    than, tam = dien_thoai(man, vung)

    if a.thu:
        Path(a.thu).mkdir(parents=True, exist_ok=True)
        for t in (0.3, 1.2, 2.0, 3.5, a.giu + 0.8, a.giu + 3):
            khung(nen, than, tam, t, a.giu).save(Path(a.thu) / f"khung_{t:05.1f}.jpg", quality=85)
        return

    u = urlparse(a.url)
    ma_ghep = dict(p.split("=", 1) for p in u.query.split("&") if "=" in p).get("c", "")
    ctx = ssl.create_default_context(cafile=str(BASE / "data" / "chung_chi" / "cert.pem"))
    ctx.check_hostname = False                                       # chứng chỉ cấp cho IP mạng LAN; nối qua 127.0.0.1

    def goi(method, duong, body=None, headers=None):
        c = http.client.HTTPSConnection("127.0.0.1", u.port, context=ctx, timeout=20)
        c.request(method, duong, body=body, headers=headers or {})
        r = c.getresponse()
        data = r.read()
        hd = dict(r.getheaders())
        c.close()
        return r.status, data, hd

    st, _, hd = goi("GET", f"/camera?c={ma_ghep}")
    cookie = (hd.get("Set-Cookie") or "").split(";")[0]
    if st != 303 or not cookie:
        sys.exit(f"Không ghép được camera ({st})")
    bat_dau, n, da_bao = time.time(), 0, set()
    while True:
        t = time.time() - bat_dau
        if t > a.giay:
            break
        st, data, _ = goi("POST", "/api/mo-phong/khung", jpeg(khung(nen, than, tam, t, a.giu)),
                          {"Content-Type": "image/jpeg", "Cookie": cookie})
        if st != 200:
            sys.exit(f"Máy chủ từ chối khung hình ({st})")
        ma = json.loads(data).get("ma_moi")
        if ma and ma not in da_bao:
            da_bao.add(ma)
            print("MA", ma, flush=True)
        n += 1
        time.sleep(max(0.0, bat_dau + n / FPS - time.time()))
    print("XONG", n, flush=True)


if __name__ == "__main__":
    main()
